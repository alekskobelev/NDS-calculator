# -*- coding: utf-8 -*-
"""Вкладка 7: Журнал расчётов и сохранённые шаблоны (JsonStore)."""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox
from typing import Any, Callable

from ...core.models import HistoryEntry, TemplateItem
from ...storage.json_store import JsonStore
from ..widgets import ActionButton, Card, StyledEntry
from .base import BaseTab, SegmentedToggle


_MODE_LABELS: dict[str, str] = {
    "all": "Все",
    "add": "Начислить",
    "extract": "Выделить",
    "advance": "Авансы",
    "prepayment": "Предоплата",
    "estimate": "Смета",
    "compare": "Сравнение",
}


class HistoryTab(BaseTab):
    """Вкладка просмотра истории расчётов и управления шаблонами."""

    tab_id = "history"
    tab_title = "История"
    show_action_bar = False

    def __init__(
        self,
        parent: tk.Misc,
        *,
        on_open_payload: Callable[[str, dict[str, Any]], Any] | None = None,
        get_active_snapshot: Callable[[], TemplateItem | None] | None = None,
        **kwargs: Any,
    ) -> None:
        self._on_open_payload = on_open_payload
        super().__init__(parent, get_active_snapshot=get_active_snapshot, **kwargs)
        if self._store is None:
            self._store = JsonStore()

        self._cached_history: list[HistoryEntry] = []
        self._cached_templates: list[TemplateItem] = []
        self._cache_loaded: bool = False
        self._item_cards: list[tuple[Card, list[tuple[tk.Label, str, str]], list[tk.Frame], list[ActionButton]]] = []
        self._build_ui()
        self.refresh(reload=True)

    def _build_ui(self) -> None:
        ctrl_card = self._register_widget(
            Card(
                self.body,
                title="История расчётов и шаблоны",
                subtitle="Двойной клик открывает расчёт в нужной вкладке",
                theme=self._theme,
                fonts=self._fonts,
                pady=8,
            )
        )
        ctrl_card.pack(fill="x", pady=(0, 8))

        # Секция и основные кнопки (используем grid справа, чтобы порядок не сбивался)
        top_row = self._make_frame(ctrl_card, bg_key="surface")
        top_row.pack(fill="x", pady=(0, 6))

        self.toggle_section = self._register_widget(
            SegmentedToggle(
                top_row,
                [("history", "Журнал расчётов"), ("templates", "Шаблоны")],
                initial="history",
                on_change=lambda _v: self.refresh(reload=False),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=10,
                pady_btn=4,
            )
        )
        self.toggle_section.pack(side="left")

        right_btns = self._make_frame(top_row, bg_key="surface")
        right_btns.pack(side="right")

        self.btn_refresh = self._register_widget(
            ActionButton(
                right_btns,
                text="Обновить",
                command=lambda: self.refresh(reload=True),
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_refresh.grid(row=0, column=0, padx=(0, 6))

        self.btn_clear_all = self._register_widget(
            ActionButton(
                right_btns,
                text="Очистить журнал",
                command=self._on_clear_history,
                variant="secondary",
                theme=self._theme,
                fonts=self._fonts,
                padx=10,
                pady=4,
            )
        )
        self.btn_clear_all.grid(row=0, column=1)

        # Строка быстрого сохранения текущего расчёта в шаблон
        tpl_row = self._make_frame(ctrl_card, bg_key="surface")
        tpl_row.pack(fill="x", pady=(0, 3))

        self._make_label(
            tpl_row,
            text="Шаблон:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 8))

        self.entry_tpl_name = self._register_widget(
            StyledEntry(
                tpl_row,
                default_value="",
                unit="",
                theme=self._theme,
                fonts=self._fonts,
                select_on_focus=True,
                show_clear_button=True,
            )
        )
        self.entry_tpl_name.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self._bind_entry_interactions(self.entry_tpl_name)

        self.btn_save_tpl = self._register_widget(
            ActionButton(
                tpl_row,
                text="Сохранить текущий как шаблон",
                command=self._on_save_current_template,
                variant="primary",
                theme=self._theme,
                fonts=self._fonts,
                padx=11,
                pady=4,
            )
        )
        self.btn_save_tpl.pack(side="right")

        self.lbl_tpl_preview = self._make_label(
            ctrl_card,
            text="",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
            anchor="w",
        )
        self.lbl_tpl_preview.pack(fill="x", pady=(0, 6))

        # Поиск и фильтр по режиму
        search_row = self._make_frame(ctrl_card, bg_key="surface")
        search_row.pack(fill="x", pady=(0, 5))

        self._make_label(
            search_row,
            text="Поиск:",
            fg_key="muted",
            bg_key="surface",
            font_key="ui_sm",
        ).pack(side="left", padx=(0, 8))

        self.entry_search = self._register_widget(
            StyledEntry(
                search_row,
                default_value="",
                unit="",
                theme=self._theme,
                fonts=self._fonts,
                on_change=lambda _v: self.refresh(reload=False),
                on_clear=lambda: self.refresh(reload=False),
                select_on_focus=False,
                show_clear_button=True,
            )
        )
        self.entry_search.pack(side="left", fill="x", expand=True)
        self._bind_entry_interactions(self.entry_search)

        filter_row = self._make_frame(ctrl_card, bg_key="surface")
        filter_row.pack(fill="x")
        self.toggle_mode_filter = self._register_widget(
            SegmentedToggle(
                filter_row,
                list(_MODE_LABELS.items()),
                initial="all",
                on_change=lambda _v: self.refresh(reload=False),
                theme=self._theme,
                fonts=self._fonts,
                padx_btn=7,
                pady_btn=2,
            )
        )
        self.toggle_mode_filter.pack(side="left")

        # Список элементов
        self.list_container = self._make_frame(self.body, bg_key="bg")
        self.list_container.pack(fill="both", expand=True)

    def _clear_list(self) -> None:
        for child in self.list_container.winfo_children():
            child.destroy()
        self._item_cards.clear()

    def _matches_filter(self, mode: str, text_blobs: tuple[str, ...]) -> bool:
        mode_filter = self.toggle_mode_filter.get()
        if mode_filter != "all" and mode != mode_filter:
            return False
        query = self.entry_search.get().strip().lower()
        if not query:
            return True
        combined = " ".join(text_blobs).lower()
        return query in combined

    def _update_snapshot_preview(self) -> None:
        if self._get_active_snapshot is None:
            self.lbl_tpl_preview.configure(text="")
            return
        try:
            snap = self._get_active_snapshot()
        except Exception:
            snap = None
        if snap is None:
            self.lbl_tpl_preview.configure(text="Текущий расчёт: нет активных данных для сохранения")
        else:
            mode_txt = _MODE_LABELS.get(snap.mode, snap.mode)
            if snap.name.lower().startswith(mode_txt.lower()):
                preview = f"Будет сохранён: {snap.name}"
            else:
                preview = f"Будет сохранён: {mode_txt} — {snap.name}"
            self.lbl_tpl_preview.configure(text=preview)

    def _reload_store_cache(self) -> None:
        if self._store is None:
            self._cached_history = []
            self._cached_templates = []
            self._cache_loaded = True
            return
        try:
            self._cached_history = self._store.load_history()
            self._cached_templates = self._store.load_templates()
            self._cache_loaded = True
        except OSError as exc:
            self._notify_status(f"Ошибка чтения журнала/шаблонов: {exc}", is_error=True)

    def refresh(self, *, reload: bool = True) -> None:
        self._clear_list()
        if self._store is None:
            return

        if reload or not self._cache_loaded:
            self._reload_store_cache()
        self._update_snapshot_preview()

        section = self.toggle_section.get()
        if section == "history":
            self.btn_clear_all.grid()
            entries = [
                e
                for e in self._cached_history
                if self._matches_filter(e.mode, (e.title, e.rate_label, e.summary_text, e.timestamp))
            ]
            if not entries:
                self._render_empty(
                    "История расчётов пуста.\n"
                    "Расчёты сохраняются автоматически при копировании сводки или экспорте в Excel."
                )
                return
            for entry in entries:
                self._render_history_card(entry)
        else:
            self.btn_clear_all.grid_remove()
            templates = [
                t
                for t in self._cached_templates
                if self._matches_filter(t.mode, (t.name, _MODE_LABELS.get(t.mode, t.mode), t.created_at))
            ]
            if not templates:
                self._render_empty(
                    "Сохранённых шаблонов пока нет.\n"
                    "Введите название выше и нажмите «Сохранить текущий как шаблон»."
                )
                return
            for tpl in templates:
                self._render_template_card(tpl)

    def _render_empty(self, text: str) -> None:
        card = Card(self.list_container, theme=self._theme, fonts=self._fonts)
        card.pack(fill="x", pady=(0, 8))
        lbl = tk.Label(
            card,
            text=text,
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui"],
            justify="center",
            pady=18,
        )
        lbl.pack(fill="x")
        self._item_cards.append((card, [(lbl, "muted", "ui")], [], []))

    def _open_item(self, mode: str, payload: dict[str, Any]) -> None:
        if self._on_open_payload is not None:
            self._on_open_payload(mode, payload)
        elif self._on_transfer is not None:
            self._on_transfer(mode, payload)

    def _render_history_card(self, entry: HistoryEntry) -> None:
        card = Card(self.list_container, theme=self._theme, fonts=self._fonts, padx=14, pady=10)
        card.pack(fill="x", pady=(0, 8))

        labels: list[tuple[tk.Label, str, str]] = []
        frames: list[tk.Frame] = []
        buttons: list[ActionButton] = []

        hdr = tk.Frame(card, bg=self._theme["surface"])
        hdr.pack(fill="x")
        frames.append(hdr)

        mode_txt = _MODE_LABELS.get(entry.mode, entry.mode)
        title_lbl = tk.Label(
            hdr,
            text=entry.title,
            bg=self._theme["surface"],
            fg=self._theme["text"],
            font=self._fonts["ui_bold"],
            anchor="w",
        )
        title_lbl.pack(side="left", fill="x", expand=True)
        labels.append((title_lbl, "text", "ui_bold"))

        meta_lbl = tk.Label(
            hdr,
            text=f"{mode_txt} • {entry.rate_label} • {entry.timestamp}",
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui_sm"],
            anchor="e",
        )
        meta_lbl.pack(side="right")
        labels.append((meta_lbl, "muted", "ui_sm"))

        summary_lines = entry.summary_text.splitlines()
        if len(summary_lines) > 12:
            preview_text = "\n".join(summary_lines[:12]) + f"\n… (ещё {len(summary_lines) - 12} строк)"
        else:
            preview_text = "\n".join(summary_lines)

        summary_lbl = tk.Label(
            card,
            text=preview_text,
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui_sm"],
            justify="left",
            anchor="w",
        )
        summary_lbl.pack(fill="x", pady=(6, 8))
        labels.append((summary_lbl, "muted", "ui_sm"))

        actions = tk.Frame(card, bg=self._theme["surface"])
        actions.pack(fill="x")
        frames.append(actions)

        btn_open = ActionButton(
            actions,
            text="Открыть",
            command=lambda m=entry.mode, p=entry.payload: self._open_item(m, p),
            variant="primary",
            theme=self._theme,
            fonts=self._fonts,
            padx=10,
            pady=3,
        )
        btn_open.pack(side="left", padx=(0, 6))
        buttons.append(btn_open)

        btn_copy = ActionButton(
            actions,
            text="Копировать сводку",
            command=lambda txt=entry.summary_text: self._handle_copy_text(txt, "Сводка из истории скопирована"),
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
            padx=10,
            pady=3,
        )
        btn_copy.pack(side="left")
        buttons.append(btn_copy)

        btn_del = ActionButton(
            actions,
            text="Удалить",
            command=lambda eid=entry.id: self._delete_history_entry(eid),
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
            padx=10,
            pady=3,
        )
        btn_del.pack(side="right")
        buttons.append(btn_del)

        for w in (card, hdr, title_lbl, meta_lbl, summary_lbl):
            w.bind("<Double-Button-1>", lambda _e, m=entry.mode, p=entry.payload: self._open_item(m, p), add="+")

        self._item_cards.append((card, labels, frames, buttons))

    def _render_template_card(self, tpl: TemplateItem) -> None:
        card = Card(self.list_container, theme=self._theme, fonts=self._fonts, padx=14, pady=10)
        card.pack(fill="x", pady=(0, 8))

        labels: list[tuple[tk.Label, str, str]] = []
        frames: list[tk.Frame] = []
        buttons: list[ActionButton] = []

        hdr = tk.Frame(card, bg=self._theme["surface"])
        hdr.pack(fill="x", pady=(0, 8))
        frames.append(hdr)

        title_lbl = tk.Label(
            hdr,
            text=tpl.name,
            bg=self._theme["surface"],
            fg=self._theme["text"],
            font=self._fonts["ui_bold"],
            anchor="w",
        )
        title_lbl.pack(side="left", fill="x", expand=True)
        labels.append((title_lbl, "text", "ui_bold"))

        mode_txt = _MODE_LABELS.get(tpl.mode, tpl.mode)
        meta_lbl = tk.Label(
            hdr,
            text=f"{mode_txt} • {tpl.created_at}",
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui_sm"],
            anchor="e",
        )
        meta_lbl.pack(side="right")
        labels.append((meta_lbl, "muted", "ui_sm"))

        actions = tk.Frame(card, bg=self._theme["surface"])
        actions.pack(fill="x")
        frames.append(actions)

        btn_open = ActionButton(
            actions,
            text="Открыть шаблон",
            command=lambda m=tpl.mode, p=tpl.payload: self._open_item(m, p),
            variant="primary",
            theme=self._theme,
            fonts=self._fonts,
            padx=10,
            pady=3,
        )
        btn_open.pack(side="left", padx=(0, 6))
        buttons.append(btn_open)

        btn_del = ActionButton(
            actions,
            text="Удалить",
            command=lambda tid=tpl.id: self._delete_template(tid),
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
            padx=10,
            pady=3,
        )
        btn_del.pack(side="right")
        buttons.append(btn_del)

        for w in (card, hdr, title_lbl, meta_lbl):
            w.bind("<Double-Button-1>", lambda _e, m=tpl.mode, p=tpl.payload: self._open_item(m, p), add="+")

        self._item_cards.append((card, labels, frames, buttons))

    def _on_save_current_template(self) -> None:
        if self._store is None:
            return
        if self._get_active_snapshot is None:
            self._notify_status("Сохранение шаблона недоступно в автономном режиме", is_error=True)
            return

        snapshot = self._get_active_snapshot()
        if snapshot is None:
            self._notify_status("Перейдите на вкладку расчёта с корректными данными", is_error=True)
            return

        custom_name = self.entry_tpl_name.get().strip()
        if custom_name:
            snapshot.name = custom_name

        try:
            self._cached_templates = self._store.save_template(snapshot)
        except OSError as exc:
            self._notify_status(f"Не удалось сохранить шаблон: {exc}", is_error=True)
            return

        self.entry_tpl_name.set("")
        self.toggle_section.set("templates", notify=False)
        self.refresh(reload=False)
        self._notify_status(f"Шаблон «{snapshot.name}» сохранён", is_error=False)
        self._notify_toast(f"Шаблон сохранён: {snapshot.name}", kind="success", duration_ms=2500)

    def _delete_history_entry(self, entry_id: str) -> None:
        if self._store is None:
            return
        try:
            self._cached_history = self._store.delete_history_entry(entry_id)
        except OSError as exc:
            self._notify_status(f"Не удалось удалить запись: {exc}", is_error=True)
            return
        self.refresh(reload=False)
        self._notify_status("Запись удалена из журнала", is_error=False)

    def _delete_template(self, template_id: str) -> None:
        if self._store is None:
            return
        try:
            self._cached_templates = self._store.delete_template(template_id)
        except OSError as exc:
            self._notify_status(f"Не удалось удалить шаблон: {exc}", is_error=True)
            return
        self.refresh(reload=False)
        self._notify_status("Шаблон удалён", is_error=False)

    def _on_clear_history(self) -> None:
        if self._store is None:
            return
        try:
            if not self._cached_history and not self._store.load_history():
                self._notify_status("История уже пуста", is_error=False)
                return
        except OSError as exc:
            self._notify_status(f"Ошибка чтения истории: {exc}", is_error=True)
            return

        confirmed = messagebox.askyesno(
            "Очистка истории",
            "Удалить все записи из журнала расчётов?",
            parent=self.winfo_toplevel(),
        )
        if not confirmed:
            return

        try:
            self._store.clear_history()
            self._cached_history = []
        except OSError as exc:
            self._notify_status(f"Не удалось очистить журнал: {exc}", is_error=True)
            return

        self.refresh(reload=False)
        self._notify_status("Журнал истории очищен", is_error=False)

    def focus_primary(self) -> None:
        self.entry_search.entry.focus_set()

    def apply_theme(self, theme: dict[str, str], fonts: dict[str, Any] | None = None) -> None:
        super().apply_theme(theme, fonts)
        for card, labels, frames, buttons in self._item_cards:
            card.apply_theme(theme, self._fonts)
            for frm in frames:
                frm.configure(bg=theme["surface"])
            for lbl, fg_key, font_key in labels:
                lbl.configure(bg=theme["surface"], fg=theme[fg_key], font=self._fonts[font_key])
            for btn in buttons:
                btn.apply_theme(theme, self._fonts)
