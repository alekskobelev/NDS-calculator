# -*- coding: utf-8 -*-
"""Переиспользуемые UI-компоненты и микровзаимодействия для Калькулятора НДС PRO."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation
import tkinter as tk
from tkinter import ttk
from typing import Any, Callable, Sequence
import weakref

from ..core.formatters import format_rub
from ..core.math import make_custom_vat_rate
from ..core.models import VAT_PRESETS
from .theme import THEMES, resolve_fonts


def _build_default_rates() -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = [
        {
            "code": r.code,
            "label": r.label,
            "rate": r.rate,
            "is_exempt": r.is_exempt,
        }
        for r in VAT_PRESETS
    ]
    items.append({"code": "custom", "label": "Другая...", "rate": None, "is_exempt": False})
    return items


def bind_clipboard_shortcuts(root: tk.Misc) -> None:
    """Обеспечивает работу Ctrl+C/V/X/A независимо от раскладки клавиатуры на Windows."""

    def _on_ctrl_keypress(event: tk.Event) -> str | None:
        # Игнорируем AltGr (0x20000) и Shift (0x0001), чтобы Ctrl+Shift+* не перехватывались
        if event.state & 0x20001:
            return None

        widget = event.widget
        if not isinstance(widget, (tk.Entry, ttk.Entry, tk.Text)):
            return None

        keycode = getattr(event, "keycode", 0)
        keysym_low = (getattr(event, "keysym", "") or "").lower()

        if keycode == 65:  # A
            if isinstance(widget, tk.Text):
                widget.tag_add("sel", "1.0", "end-1c")
                widget.mark_set("insert", "end-1c")
            else:
                widget.selection_range(0, tk.END)
                widget.icursor(tk.END)
            return "break"

        if keysym_low in ("c", "v", "x"):
            return None

        action_map = {
            67: "<<Copy>>",
            86: "<<Paste>>",
            88: "<<Cut>>",
        }
        virtual_event = action_map.get(keycode)
        if virtual_event is not None:
            widget.event_generate(virtual_event)
            return "break"
        return None

    root.bind_all("<Control-KeyPress>", _on_ctrl_keypress, add="+")


def _install_scroll_router(toplevel: tk.Misc, frame: "ScrollableFrame") -> None:
    """Устанавливает единый роутер прокрутки колесом мыши на уровне окна без утечки биндингов."""
    registry: weakref.WeakSet[ScrollableFrame] | None = getattr(
        toplevel, "_nds_scroll_frames", None
    )
    if registry is None:
        registry = weakref.WeakSet()
        setattr(toplevel, "_nds_scroll_frames", registry)
    registry.add(frame)

    if getattr(toplevel, "_nds_wheel_router_installed", False):
        return

    def _route_mousewheel(event: tk.Event) -> None:
        try:
            under = toplevel.winfo_containing(event.x_root, event.y_root)
        except (tk.TclError, KeyError):
            under = None
        if under is None:
            return

        active_frames: weakref.WeakSet[ScrollableFrame] | None = getattr(
            toplevel, "_nds_scroll_frames", None
        )
        if not active_frames:
            return

        curr: tk.Misc | None = under
        while curr is not None:
            if isinstance(curr, ScrollableFrame) and curr in active_frames:
                if curr.winfo_exists() and curr._can_scroll:
                    delta = -1 if event.delta > 0 else 1
                    curr._canvas.yview_scroll(delta, "units")
                    return
            curr = getattr(curr, "master", None)

    toplevel.bind("<MouseWheel>", _route_mousewheel, add="+")
    setattr(toplevel, "_nds_wheel_router_installed", True)


class ScrollableFrame(tk.Frame):
    """Вертикально прокручиваемый контейнер с автоскрытием скроллбара и единым роутером колеса."""

    def __init__(
        self,
        parent: tk.Misc,
        theme: dict[str, str] | None = None,
        bg_key: str = "bg",
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._bg_key = bg_key
        super().__init__(parent, bg=self._theme[self._bg_key], **kwargs)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        self._canvas = tk.Canvas(
            self,
            bg=self._theme[self._bg_key],
            highlightthickness=0,
            borderwidth=0,
        )
        self._scrollbar = ttk.Scrollbar(
            self,
            orient="vertical",
            command=self._canvas.yview,
            style="Modern.Vertical.TScrollbar",
        )
        self._canvas.configure(yscrollcommand=self._scrollbar.set)

        self._canvas.grid(row=0, column=0, sticky="nsew")
        self._scrollbar.grid(row=0, column=1, sticky="ns")
        self._scrollbar.grid_remove()

        self.content = tk.Frame(self._canvas, bg=self._theme[self._bg_key])
        self._window_id = self._canvas.create_window((0, 0), window=self.content, anchor="nw")
        self._can_scroll = False
        self._toplevel_ref: tk.Misc | None = None

        self.content.bind("<Configure>", self._sync_scroll_region)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self.bind("<Destroy>", self._on_destroy, add="+")

        self._register_router()
        self.after_idle(self._sync_scroll_region)

    @property
    def body(self) -> tk.Frame:
        return self.content

    def _register_router(self) -> None:
        try:
            top = self.winfo_toplevel()
        except tk.TclError:
            return
        self._toplevel_ref = top
        _install_scroll_router(top, self)

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        top = self._toplevel_ref
        if top is not None:
            registry = getattr(top, "_nds_scroll_frames", None)
            if registry is not None:
                registry.discard(self)

    def _on_canvas_configure(self, event: tk.Event) -> None:
        if not self.winfo_exists():
            return
        self._canvas.itemconfigure(self._window_id, width=event.width)
        self._sync_scroll_region()

    def _sync_scroll_region(self, _event: tk.Event | None = None) -> None:
        if not self.winfo_exists() or not self._canvas.winfo_exists():
            return
        bbox = self._canvas.bbox("all")
        if bbox is not None:
            self._canvas.configure(scrollregion=bbox)
        self._update_scrollbar_visibility()

    def _update_scrollbar_visibility(self) -> None:
        if not self.winfo_exists() or not self._canvas.winfo_exists():
            return
        canvas_h = self._canvas.winfo_height()
        content_h = self.content.winfo_reqheight()
        if canvas_h > 1 and content_h > canvas_h + 6:
            self._can_scroll = True
            self._scrollbar.grid()
        else:
            self._can_scroll = False
            self._scrollbar.grid_remove()
            self._canvas.yview_moveto(0.0)

    def set_viewport_height(self, height: int) -> None:
        """Устанавливает высоту видимой области прокрутки (без прямого доступа к _canvas)."""
        self._canvas.configure(height=max(40, int(height)))
        self._update_scrollbar_visibility()

    def scroll_to_top(self) -> None:
        self._canvas.yview_moveto(0.0)

    def apply_theme(self, theme: dict[str, str]) -> None:
        self._theme = theme
        bg = theme[self._bg_key]
        self.configure(bg=bg)
        self._canvas.configure(bg=bg)
        self.content.configure(bg=bg)


class Card(tk.Frame):
    """Карточка-контейнер с тонкой рамкой, заголовком и поддержкой тем."""

    def __init__(
        self,
        parent: tk.Misc,
        title: str | None = None,
        subtitle: str | None = None,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        bg_key: str = "surface",
        padx: int = 16,
        pady: int = 10,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._bg_key = bg_key

        card_bg = self._theme[self._bg_key]
        super().__init__(
            parent,
            bg=card_bg,
            highlightbackground=self._theme["border"],
            highlightcolor=self._theme["border"],
            highlightthickness=1,
            padx=padx,
            pady=pady,
            **kwargs,
        )

        self.header_frame: tk.Frame | None = None
        self.title_label: tk.Label | None = None
        self.subtitle_label: tk.Label | None = None

        if title or subtitle:
            self.header_frame = tk.Frame(self, bg=card_bg)
            self.header_frame.pack(fill="x", pady=(0, 6))
            if title:
                self.title_label = tk.Label(
                    self.header_frame,
                    text=title,
                    bg=card_bg,
                    fg=self._theme["text"],
                    font=self._fonts["card_title"],
                    anchor="w",
                )
                self.title_label.pack(side="left")
            if subtitle:
                self.subtitle_label = tk.Label(
                    self.header_frame,
                    text=subtitle,
                    bg=card_bg,
                    fg=self._theme["muted"],
                    font=self._fonts["ui_sm"],
                    anchor="e",
                )
                self.subtitle_label.pack(side="right")

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        card_bg = theme[self._bg_key]
        self.configure(
            bg=card_bg,
            highlightbackground=theme["border"],
            highlightcolor=theme["border"],
        )
        if self.header_frame is not None:
            self.header_frame.configure(bg=card_bg)
        if self.title_label is not None:
            self.title_label.configure(
                bg=card_bg,
                fg=theme["text"],
                font=self._fonts["card_title"],
            )
        if self.subtitle_label is not None:
            self.subtitle_label.configure(
                bg=card_bg,
                fg=theme["muted"],
                font=self._fonts["ui_sm"],
            )


class ActionButton(tk.Frame):
    """Единая кнопка с 1px-рамкой без пунктирной фокусировки (primary/secondary/chip/ghost)."""

    def __init__(
        self,
        parent: tk.Misc,
        text: str,
        command: Callable[[], Any] | None = None,
        variant: str = "secondary",
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        active: bool = False,
        takefocus: int = 1,
        padx: int | None = None,
        pady: int | None = None,
        state: str = "normal",
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._variant = variant
        self._is_active = bool(active)
        self._is_hovered = False
        self._is_focused = False
        self._is_pressed = False
        self._fg_override: str | None = None
        self._command = command
        self._btn_state = state
        self._btn_text = text

        if padx is None:
            padx = 10 if variant in ("chip", "ghost") else 14
        if pady is None:
            pady = 4 if variant in ("chip", "ghost") else 6

        super().__init__(
            parent,
            relief="flat",
            borderwidth=0,
            highlightthickness=1,
            cursor="hand2" if state != "disabled" else "arrow",
            takefocus=takefocus,
            **kwargs,
        )

        self._label = tk.Label(
            self,
            text=text,
            padx=padx,
            pady=pady,
            cursor="hand2" if state != "disabled" else "arrow",
        )
        self._label.pack(fill="both", expand=True)

        for w in (self, self._label):
            w.bind("<Enter>", self._on_enter, add="+")
            w.bind("<Leave>", self._on_leave, add="+")
            w.bind("<ButtonPress-1>", self._on_press, add="+")
            w.bind("<ButtonRelease-1>", self._on_release, add="+")

        self.bind("<FocusIn>", self._on_focus_in, add="+")
        self.bind("<FocusOut>", self._on_focus_out, add="+")
        self.bind("<Return>", self._on_key_activate, add="+")
        self.bind("<space>", self._on_key_activate, add="+")

        self._refresh_visuals()

    def _compute_colors(self) -> tuple[str, str, str, Any]:
        t = self._theme
        disabled = self._btn_state == "disabled"

        if self._variant == "primary":
            bg = (
                t["primary_hover"]
                if (self._is_hovered or self._is_pressed) and not disabled
                else t["primary"]
            )
            border = bg
            fg = t["on_primary"]
            font = self._fonts["button_bold"]
        elif self._variant == "chip":
            if self._is_active:
                bg = t["primary_soft"]
                border = t["primary"]
                fg = t["primary"]
                font = self._fonts["button_bold"]
            else:
                bg = t["pill_hover"] if self._is_hovered and not disabled else t["pill_bg"]
                border = (
                    t["input_border_hover"]
                    if self._is_hovered and not disabled
                    else t["border"]
                )
                fg = t["text"]
                font = self._fonts["button"]
        elif self._variant == "ghost":
            bg = t["pill_bg"] if self._is_hovered and not disabled else t["surface"]
            border = t["border"] if self._is_hovered and not disabled else t["surface"]
            fg = t["text"] if self._is_hovered and not disabled else t["muted"]
            font = self._fonts["button"]
        else:  # secondary
            bg = t["surface_alt"] if self._is_hovered and not disabled else t["surface"]
            border = (
                t["input_border_hover"]
                if self._is_hovered and not disabled
                else t["input_border"]
            )
            fg = t["text"]
            font = self._fonts["button"]

        if disabled:
            fg = t["muted"]
        elif self._fg_override is not None:
            fg = self._fg_override

        if self._is_focused and not disabled:
            border = t["primary"]

        return bg, border, fg, font

    def _refresh_visuals(self) -> None:
        bg, border, fg, font = self._compute_colors()
        cursor = "arrow" if self._btn_state == "disabled" else "hand2"
        super().configure(
            bg=bg,
            highlightbackground=border,
            highlightcolor=self._theme["primary"],
            cursor=cursor,
        )
        self._label.configure(bg=bg, fg=fg, font=font, cursor=cursor)

    def _on_enter(self, _event: tk.Event) -> None:
        if self._btn_state == "disabled":
            return
        self._is_hovered = True
        self._refresh_visuals()

    def _on_leave(self, _event: tk.Event) -> None:
        self._is_hovered = False
        self._is_pressed = False
        self._refresh_visuals()

    def _on_press(self, _event: tk.Event) -> None:
        if self._btn_state == "disabled":
            return
        self._is_pressed = True
        self._refresh_visuals()

    def _on_release(self, event: tk.Event) -> None:
        was_pressed = self._is_pressed
        self._is_pressed = False
        self._refresh_visuals()
        if not was_pressed or self._btn_state == "disabled":
            return
        try:
            w = self.winfo_containing(event.x_root, event.y_root)
        except (tk.TclError, KeyError):
            w = None
        if w is self or w is self._label:
            self.invoke()

    def _on_focus_in(self, _event: tk.Event) -> None:
        self._is_focused = True
        self._refresh_visuals()

    def _on_focus_out(self, _event: tk.Event) -> None:
        self._is_focused = False
        self._refresh_visuals()

    def _on_key_activate(self, _event: tk.Event) -> str:
        self.invoke()
        return "break"

    def invoke(self) -> Any:
        if self._btn_state == "disabled" or self._command is None:
            return None
        return self._command()

    def configure(self, cnf: dict[str, Any] | None = None, **kw: Any) -> Any:  # type: ignore[override]
        opts: dict[str, Any] = {}
        if cnf:
            opts.update(cnf)
        opts.update(kw)

        need_refresh = False
        if "text" in opts:
            self._btn_text = str(opts.pop("text"))
            self._label.configure(text=self._btn_text)
        if "command" in opts:
            self._command = opts.pop("command")
        if "state" in opts:
            self._btn_state = str(opts.pop("state"))
            need_refresh = True
        if "padx" in opts:
            self._label.configure(padx=opts.pop("padx"))
        if "pady" in opts:
            self._label.configure(pady=opts.pop("pady"))

        res = super().configure(**opts) if opts else None
        if need_refresh:
            self._refresh_visuals()
        return res

    config = configure  # type: ignore[assignment]

    def cget(self, key: str) -> Any:  # type: ignore[override]
        if key == "text":
            return self._btn_text
        if key == "state":
            return self._btn_state
        return super().cget(key)

    def set_active(self, is_active: bool) -> None:
        self._is_active = bool(is_active)
        self._refresh_visuals()

    def set_variant(self, variant: str) -> None:
        self._variant = variant
        self._refresh_visuals()

    def set_fg_override(self, color: str | None) -> None:
        self._fg_override = color
        self._refresh_visuals()

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        self._refresh_visuals()


class SidebarNav(tk.Frame):
    """Современная левая боковая навигация с секциями, левой акцентной полосой и hover."""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        on_select: Callable[[str], Any] | None = None,
        width: int = 195,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._on_select = on_select
        self._nav_width = width
        self._active_id: str | None = None
        self._hovered_id: str | None = None
        self._groups: dict[str, tuple[tk.Frame, tk.Label]] = {}
        self._items: dict[str, dict[str, Any]] = {}

        super().__init__(
            parent,
            bg=self._theme["sidebar_bg"],
            width=width,
            **kwargs,
        )
        self.pack_propagate(False)

        self._divider = tk.Frame(self, bg=self._theme["sidebar_border"], width=1)
        self._divider.pack(side="right", fill="y")

        self._inner = tk.Frame(self, bg=self._theme["sidebar_bg"], pady=10)
        self._inner.pack(side="left", fill="both", expand=True)

    def add_item(
        self,
        tab_id: str,
        title: str,
        *,
        group: str = "Расчёты",
    ) -> None:
        if group not in self._groups:
            grp_frame = tk.Frame(self._inner, bg=self._theme["sidebar_bg"])
            grp_frame.pack(fill="x", pady=(6 if self._groups else 0, 2))
            grp_lbl = tk.Label(
                grp_frame,
                text=group.upper(),
                bg=self._theme["sidebar_bg"],
                fg=self._theme["muted"],
                font=self._fonts["ui_sm_bold"],
                anchor="w",
                padx=14,
                pady=4,
            )
            grp_lbl.pack(fill="x")
            self._groups[group] = (grp_frame, grp_lbl)

        grp_frame, _ = self._groups[group]
        row = tk.Frame(grp_frame, bg=self._theme["sidebar_bg"], cursor="hand2")
        row.pack(fill="x", padx=8, pady=1)

        indicator = tk.Frame(row, bg=self._theme["sidebar_bg"], width=3)
        indicator.pack(side="left", fill="y")

        label = tk.Label(
            row,
            text=title,
            bg=self._theme["sidebar_bg"],
            fg=self._theme["text"],
            font=self._fonts["ui"],
            anchor="w",
            padx=11,
            pady=7,
            cursor="hand2",
        )
        label.pack(side="left", fill="x", expand=True)

        self._items[tab_id] = {
            "row": row,
            "indicator": indicator,
            "label": label,
            "title": title,
            "group": group,
        }

        for w in (row, indicator, label):
            w.bind("<Button-1>", lambda _e, tid=tab_id: self.set_active(tid, notify=True), add="+")
            w.bind("<Enter>", lambda _e, tid=tab_id: self._set_hover(tid), add="+")
            w.bind("<Leave>", lambda _e, tid=tab_id: self._clear_hover(tid), add="+")

        if self._active_id is None:
            self.set_active(tab_id, notify=False)
        else:
            self._refresh_item(tab_id)

    def _set_hover(self, tab_id: str) -> None:
        if self._hovered_id == tab_id:
            return
        prev = self._hovered_id
        self._hovered_id = tab_id
        if prev is not None and prev in self._items:
            self._refresh_item(prev)
        if tab_id in self._items:
            self._refresh_item(tab_id)

    def _clear_hover(self, tab_id: str) -> None:
        if self._hovered_id == tab_id:
            self._hovered_id = None
            self._refresh_item(tab_id)

    def _refresh_item(self, tab_id: str) -> None:
        item = self._items.get(tab_id)
        if item is None:
            return
        t = self._theme
        is_active = tab_id == self._active_id
        is_hover = tab_id == self._hovered_id

        if is_active:
            bg = t["primary_soft"]
            ind_bg = t["primary"]
            fg = t["primary"]
            font = self._fonts["ui_bold"]
        elif is_hover:
            bg = t["sidebar_hover"]
            ind_bg = t["sidebar_hover"]
            fg = t["text"]
            font = self._fonts["ui"]
        else:
            bg = t["sidebar_bg"]
            ind_bg = t["sidebar_bg"]
            fg = t["text"]
            font = self._fonts["ui"]

        item["row"].configure(bg=bg)
        item["indicator"].configure(bg=ind_bg)
        item["label"].configure(bg=bg, fg=fg, font=font)

    def set_active(self, tab_id: str, *, notify: bool = False) -> None:
        if tab_id not in self._items:
            return
        prev = self._active_id
        self._active_id = tab_id
        if prev is not None:
            self._refresh_item(prev)
        self._refresh_item(tab_id)
        if notify and self._on_select is not None:
            self._on_select(tab_id)

    def get_active(self) -> str | None:
        return self._active_id

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts

        self.configure(bg=theme["sidebar_bg"])
        self._divider.configure(bg=theme["sidebar_border"])
        self._inner.configure(bg=theme["sidebar_bg"])

        for grp_frame, grp_lbl in self._groups.values():
            grp_frame.configure(bg=theme["sidebar_bg"])
            grp_lbl.configure(
                bg=theme["sidebar_bg"],
                fg=theme["muted"],
                font=self._fonts["ui_sm_bold"],
            )

        for tab_id in self._items:
            self._refresh_item(tab_id)


class StyledEntry(tk.Frame):
    """Поле ввода без скачка рамки при фокусе, с кнопкой очистки ×, единицей и состоянием ошибки."""

    def __init__(
        self,
        parent: tk.Misc,
        default_value: str = "",
        unit: str = "₽",
        width: int | None = None,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        on_change: Callable[[str], Any] | None = None,
        on_clear: Callable[[], Any] | None = None,
        select_on_focus: bool = True,
        show_clear_button: bool = True,
        format_thousands: bool = False,
        pad_decimals: bool | None = None,
        decimal_sep: str = ",",
        textvariable: tk.StringVar | None = None,
        justify: str = "left",
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._on_change = on_change
        self._on_clear = on_clear
        self._select_on_focus = select_on_focus
        self._show_clear_button = show_clear_button
        self._format_thousands = format_thousands or (unit == "₽")
        self._pad_decimals = (unit == "₽") if pad_decimals is None else bool(pad_decimals)
        self._decimal_sep = "," if decimal_sep != "." else "."
        self._is_focused = False
        self._is_hovered = False
        self._has_error = False
        self._unit_text = unit
        self.error_message = ""

        super().__init__(
            parent,
            bg=self._theme["surface"],
            highlightbackground=self._theme["input_border"],
            highlightcolor=self._theme["input_border"],
            highlightthickness=1,
            padx=8,
            pady=5,
            **kwargs,
        )

        self.var = textvariable if textvariable is not None else tk.StringVar(value=default_value)
        if textvariable is not None and default_value and not textvariable.get():
            textvariable.set(default_value)

        entry_kwargs: dict[str, Any] = {
            "textvariable": self.var,
            "bg": self._theme["surface"],
            "fg": self._theme["text"],
            "relief": "flat",
            "borderwidth": 0,
            "highlightthickness": 0,
            "font": self._fonts["input"],
            "insertbackground": self._theme["primary"],
            "selectbackground": self._theme["primary"],
            "selectforeground": self._theme["on_primary"],
            "justify": justify,
        }
        if width is not None:
            entry_kwargs["width"] = width

        self.entry = tk.Entry(self, **entry_kwargs)
        self.entry.pack(side="left", fill="x", expand=True)

        self.clear_btn: tk.Label | None = None
        if show_clear_button:
            self.clear_btn = tk.Label(
                self,
                text="×",
                bg=self._theme["surface"],
                fg=self._theme["muted"],
                font=self._fonts["ui_bold"],
                cursor="hand2",
                padx=4,
            )
            self.clear_btn.bind("<Button-1>", self._handle_clear_click)
            self.clear_btn.bind("<Enter>", lambda _e: self._set_clear_hover(True))
            self.clear_btn.bind("<Leave>", lambda _e: self._set_clear_hover(False))

        self.unit_label: tk.Label | None = None
        if unit:
            self._ensure_unit_label(unit)

        self._update_clear_btn_visibility()
        if self._format_thousands and self.var.get():
            self._apply_thousands_formatting()

        for w in (self, self.entry):
            w.bind("<Enter>", self._on_enter, add="+")
            w.bind("<Leave>", self._on_leave, add="+")
        self.entry.bind("<FocusIn>", self._on_focus_in, add="+")
        self.entry.bind("<FocusOut>", self._on_focus_out, add="+")
        self.entry.bind("<KeyRelease>", self._handle_key_release, add="+")
        self.var.trace_add("write", self._on_var_write)

    def _ensure_unit_label(self, unit: str) -> None:
        if self.unit_label is None:
            self.unit_label = tk.Label(
                self,
                text=unit,
                bg=self._theme["error_bg"] if self._has_error else self._theme["surface"],
                fg=self._theme["muted"],
                font=self._fonts["ui_bold"],
                padx=4,
            )
        else:
            self.unit_label.configure(text=unit)
        if not self.unit_label.winfo_manager():
            self.unit_label.pack(side="right")

    def set_unit(self, unit: str) -> None:
        """Обновляет или скрывает единицу измерения справа от поля ввода."""
        self._unit_text = unit
        is_money = unit == "₽"
        self._format_thousands = is_money
        self._pad_decimals = is_money
        if unit:
            self._ensure_unit_label(unit)
            if self.clear_btn is not None and self.clear_btn.winfo_manager():
                self.clear_btn.pack_forget()
                self.clear_btn.pack(side="right", before=self.unit_label)
        elif self.unit_label is not None and self.unit_label.winfo_manager():
            self.unit_label.pack_forget()
        if is_money and not self._is_focused and not self._has_error:
            self._apply_thousands_formatting()

    def _on_var_write(self, *_args: Any) -> None:
        self._update_clear_btn_visibility()

    def _update_clear_btn_visibility(self) -> None:
        if self.clear_btn is None:
            return
        has_text = bool(self.var.get())
        if has_text and not self.clear_btn.winfo_manager():
            if self.unit_label is not None and self.unit_label.winfo_manager():
                self.clear_btn.pack(side="right", before=self.unit_label)
            else:
                self.clear_btn.pack(side="right")
        elif not has_text and self.clear_btn.winfo_manager():
            self.clear_btn.pack_forget()

    def _set_clear_hover(self, hovered: bool) -> None:
        if self.clear_btn is None:
            return
        self.clear_btn.configure(
            fg=self._theme["danger"] if hovered else self._theme["muted"]
        )

    def _handle_clear_click(self, _event: tk.Event) -> str:
        self.clear()
        self.entry.focus_set()
        return "break"

    def _handle_key_release(self, _event: tk.Event) -> None:
        if self._on_change is not None:
            self._on_change(self.var.get())

    def _on_enter(self, _event: tk.Event) -> None:
        self._is_hovered = True
        self._refresh_visuals()

    def _on_leave(self, _event: tk.Event) -> None:
        self._is_hovered = False
        self._refresh_visuals()

    def _on_focus_in(self, _event: tk.Event) -> None:
        self._is_focused = True
        self._refresh_visuals()
        if self._select_on_focus:
            self.entry.after_idle(self.select_all)

    def _on_focus_out(self, _event: tk.Event) -> None:
        self._is_focused = False
        if self._format_thousands and not self._has_error:
            self._apply_thousands_formatting()
        self._refresh_visuals()

    def _apply_thousands_formatting(self) -> None:
        raw = self.var.get().strip()
        if not raw:
            return
        compact = raw.replace(" ", "").replace("\u00a0", "").replace("\u202f", "")
        sign = ""
        if compact[0] in ("+", "-"):
            sign = compact[0]
            compact = compact[1:]
        if not compact:
            return

        target_sep = self._decimal_sep
        if "," in compact and "." in compact:
            last_comma = compact.rfind(",")
            last_dot = compact.rfind(".")
            dec_sep = "," if last_comma > last_dot else "."
            other_sep = "." if dec_sep == "," else ","
            compact = compact.replace(other_sep, "")
            parts = compact.split(dec_sep)
        elif "," in compact:
            parts = compact.split(",")
        elif "." in compact:
            parts = compact.split(".")
        else:
            parts = [compact]

        if len(parts) > 2:
            return
        int_part = parts[0]
        frac_part = parts[1] if len(parts) == 2 else ""
        if not (int_part.isdigit() and (frac_part == "" or frac_part.isdigit())):
            return

        grouped = f"{int(int_part):,}".replace(",", " ")
        if self._pad_decimals:
            if len(frac_part) < 2:
                frac_part = frac_part.ljust(2, "0")
            formatted = f"{sign}{grouped}{target_sep}{frac_part}"
        elif frac_part:
            formatted = f"{sign}{grouped}{target_sep}{frac_part}"
        else:
            formatted = f"{sign}{grouped}"

        if formatted != raw:
            self.var.set(formatted)

    def set_decimal_sep(self, sep: str) -> None:
        """Обновляет десятичный разделитель и форматирует денежное поле."""
        self._decimal_sep = "," if sep != "." else "."
        if self._format_thousands and not self._has_error:
            self._apply_thousands_formatting()
        else:
            self.normalize_decimal_sep(self._decimal_sep)

    def normalize_decimal_sep(self, sep: str) -> None:
        """Нормализует десятичный разделитель в числовом значении поля под заданный sep (',' или '.')."""
        target = "," if sep != "." else "."
        self._decimal_sep = target
        other = "." if target == "," else ","
        raw = self.var.get().strip()
        if not raw or other not in raw or target in raw:
            return
        compact = raw.replace(" ", "").replace("\u00a0", "").replace("\u202f", "")
        unsigned = compact[1:] if compact[0] in ("+", "-") else compact
        if unsigned.count(other) == 1:
            left, right = unsigned.split(other)
            if left.isdigit() and right.isdigit():
                self.var.set(raw.replace(other, target))

    def _refresh_visuals(self) -> None:
        t = self._theme
        bg = t["error_bg"] if self._has_error else t["surface"]
        if self._has_error:
            border = t["danger"]
        elif self._is_focused:
            border = t["primary"]
        elif self._is_hovered:
            border = t["input_border_hover"]
        else:
            border = t["input_border"]

        self.configure(bg=bg, highlightbackground=border, highlightcolor=border)
        self.entry.configure(
            bg=bg,
            fg=t["text"],
            font=self._fonts["input"],
            insertbackground=t["primary"],
            selectbackground=t["primary"],
            selectforeground=t["on_primary"],
        )
        if self.clear_btn is not None:
            self.clear_btn.configure(bg=bg, fg=t["muted"], font=self._fonts["ui_bold"])
        if self.unit_label is not None:
            self.unit_label.configure(bg=bg, fg=t["muted"], font=self._fonts["ui_bold"])

    def get(self) -> str:
        return self.var.get()

    def set(self, value: str) -> None:
        self.var.set(value)
        if self._format_thousands and not self._is_focused and not self._has_error:
            self._apply_thousands_formatting()
        self._update_clear_btn_visibility()

    def clear(self) -> None:
        self.var.set("")
        self.set_error(False)
        if self._on_clear is not None:
            self._on_clear()
        elif self._on_change is not None:
            self._on_change("")

    def select_all(self) -> None:
        try:
            if self.entry.winfo_exists() and self.entry.focus_get() is self.entry:
                self.entry.selection_range(0, tk.END)
                self.entry.icursor(tk.END)
        except (tk.TclError, KeyError):
            pass

    def set_error(self, is_error: bool, message: str = "") -> None:
        self._has_error = bool(is_error)
        self.error_message = message if is_error else ""
        self._refresh_visuals()

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        self._refresh_visuals()


class RateSelector(Card):
    """Компактный однострочный селектор ставки НДС на базе VAT_PRESETS и make_custom_vat_rate."""

    def __init__(
        self,
        parent: tk.Misc,
        rates: Sequence[dict[str, Any]] | None = None,
        initial_code: str = "22",
        on_change: Callable[[Decimal | None, bool, str], Any] | None = None,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        kwargs.setdefault("padx", 14)
        kwargs.setdefault("pady", 9)
        super().__init__(parent, theme=theme, fonts=fonts, **kwargs)
        self._rates = list(rates) if rates is not None else _build_default_rates()
        self._rate_by_code = {r["code"]: r for r in self._rates}
        self._selected_code = initial_code if initial_code in self._rate_by_code else self._rates[0]["code"]
        self._on_change = on_change
        self._last_layout_width = -1

        self._main_row = tk.Frame(self, bg=self._theme["surface"])
        self._main_row.pack(fill="x")

        self._title_lbl = tk.Label(
            self._main_row,
            text="Ставка НДС:",
            bg=self._theme["surface"],
            fg=self._theme["muted"],
            font=self._fonts["ui_bold"],
        )
        self._title_lbl.pack(side="left", anchor="n", padx=(0, 10), pady=(4, 0))

        self.pills_container = tk.Frame(self._main_row, bg=self._theme["surface"])
        self.pills_container.pack(side="left", fill="x", expand=True)

        self.rate_buttons: dict[str, ActionButton] = {}
        self._flow_items: list[tk.Widget] = []

        for item in self._rates:
            code = item["code"]
            btn = ActionButton(
                self.pills_container,
                text=item["label"],
                command=lambda c=code: self.select_rate(c, notify=True),
                variant="chip",
                theme=self._theme,
                fonts=self._fonts,
                active=(code == self._selected_code),
                takefocus=0,
                padx=8,
                pady=3,
            )
            self.rate_buttons[code] = btn
            self._flow_items.append(btn)

        self.custom_rate_wrap = tk.Frame(self.pills_container, bg=self._theme["surface"])
        self.custom_rate_var = tk.StringVar()
        self.custom_entry = StyledEntry(
            self.custom_rate_wrap,
            default_value="",
            unit="%",
            width=6,
            theme=self._theme,
            fonts=self._fonts,
            on_change=lambda _v: self._handle_custom_change(notify=True),
            on_clear=lambda: self._handle_custom_change(notify=True),
            select_on_focus=True,
            show_clear_button=False,
            textvariable=self.custom_rate_var,
        )
        self.custom_entry.pack(side="left")

        self.error_label = tk.Label(
            self,
            text="",
            bg=self._theme["surface"],
            fg=self._theme["danger"],
            font=self._fonts["ui_sm"],
            anchor="w",
        )

        self.pills_container.bind("<Configure>", self._on_container_configure, add="+")
        self._sync_custom_visibility()
        self.after_idle(self._relayout_pills)

    def _on_container_configure(self, event: tk.Event) -> None:
        if abs(event.width - self._last_layout_width) >= 4:
            self._relayout_pills(event.width)

    def _relayout_pills(self, available_width: int | None = None) -> None:
        width = available_width if available_width is not None else self.pills_container.winfo_width()
        if width <= 1:
            width = 640
        self._last_layout_width = width

        items: list[tk.Widget] = list(self._flow_items)
        if self._selected_code == "custom":
            items.append(self.custom_rate_wrap)
        else:
            self.custom_rate_wrap.grid_forget()

        row = 0
        col = 0
        used_w = 0
        gap_x = 5
        gap_y = 4

        for widget in items:
            req_w = max(widget.winfo_reqwidth(), 38)
            if col > 0 and used_w + gap_x + req_w > width:
                row += 1
                col = 0
                used_w = 0
            widget.grid(
                row=row,
                column=col,
                sticky="w",
                padx=(0, gap_x),
                pady=(0, gap_y if row > 0 else 0),
            )
            used_w += (gap_x if col > 0 else 0) + req_w
            col += 1

    def _sync_custom_visibility(self) -> None:
        if self._selected_code == "custom":
            self._relayout_pills()
        else:
            self.custom_rate_wrap.grid_forget()
            self.set_custom_error(False)
            self._relayout_pills()

    def _parse_custom_rate(self) -> tuple[Decimal | None, str]:
        raw = self.custom_rate_var.get().replace("%", "").strip()
        if not raw:
            return None, "Введите процент ставки (от 0 до 100%)."
        try:
            vat_rate = make_custom_vat_rate(raw)
        except ValueError as exc:
            return None, str(exc)
        return vat_rate.rate, ""

    def _handle_custom_change(self, *, notify: bool = True) -> None:
        if self._selected_code != "custom":
            return
        rate_dec, err = self._parse_custom_rate()
        self.set_custom_error(bool(err), err)
        if notify and self._on_change is not None:
            self._on_change(rate_dec, False, self._selected_code)

    def select_rate(self, code: str, *, notify: bool = True) -> None:
        if code not in self._rate_by_code:
            return
        self._selected_code = code
        for c, btn in self.rate_buttons.items():
            btn.set_active(c == code)
        self._sync_custom_visibility()
        if code == "custom":
            if notify:
                self.custom_entry.entry.focus_set()
            self._handle_custom_change(notify=notify)
        else:
            item = self._rate_by_code[code]
            if notify and self._on_change is not None:
                self._on_change(item["rate"], bool(item["is_exempt"]), code)

    def get_selection(self) -> tuple[Decimal | None, bool, str]:
        if self._selected_code == "custom":
            rate_dec, _err = self._parse_custom_rate()
            return rate_dec, False, "custom"
        item = self._rate_by_code[self._selected_code]
        return item["rate"], bool(item["is_exempt"]), self._selected_code

    def set_custom_error(self, is_error: bool, message: str = "") -> None:
        self.custom_entry.set_error(is_error, message)
        if is_error and message:
            self.error_label.configure(text=message)
            if not self.error_label.winfo_manager():
                self.error_label.pack(anchor="w", pady=(4, 0))
        else:
            self.error_label.configure(text="")
            if self.error_label.winfo_manager():
                self.error_label.pack_forget()

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        super().apply_theme(theme, fonts)
        bg = theme[self._bg_key]
        self._main_row.configure(bg=bg)
        self._title_lbl.configure(bg=bg, fg=theme["muted"], font=self._fonts["ui_bold"])
        self.pills_container.configure(bg=bg)
        self.custom_rate_wrap.configure(bg=bg)
        self.error_label.configure(bg=bg, fg=theme["danger"], font=self._fonts["ui_sm"])
        for btn in self.rate_buttons.values():
            btn.apply_theme(theme, self._fonts)
        self.custom_entry.apply_theme(theme, self._fonts)


class ResultRow(tk.Frame):
    """Строка результата на базе format_rub с разделителем, decimal_sep и откликом копирования."""

    def __init__(
        self,
        parent: tk.Misc,
        label_text: str,
        *,
        is_bold: bool = False,
        role: str = "default",
        bg_key: str = "surface",
        show_divider: bool = True,
        decimal_sep: str = ",",
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        on_copy: Callable[[Decimal | None, bool, str], Any] | None = None,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._is_bold = is_bold
        self._role = role
        self._bg_key = bg_key
        self._show_divider = show_divider
        self._decimal_sep = "," if decimal_sep != "." else "."
        self._on_copy = on_copy

        self.value: Decimal | None = None
        self.is_exempt: bool = False
        self._formatted_text: str = "—"
        self._is_hovered = False
        self._is_flashing = False
        self._flash_after_id: str | None = None
        self._btn_after_id: str | None = None

        row_bg = self._theme[self._bg_key]
        super().__init__(parent, bg=row_bg, padx=6, pady=1, **kwargs)

        self.columnconfigure(1, weight=1)

        self.text_label = tk.Label(
            self,
            text=label_text,
            bg=row_bg,
            fg=self._theme["text"] if is_bold else self._theme["muted"],
            font=self._fonts["ui_bold"] if is_bold else self._fonts["ui"],
            anchor="w",
        )
        self.text_label.grid(row=0, column=0, sticky="w", pady=4)

        self.value_label = tk.Label(
            self,
            text="—",
            bg=row_bg,
            fg=self._theme["muted"],
            font=self._fonts["mono_bold"] if is_bold else self._fonts["mono"],
            anchor="e",
            cursor="hand2",
        )
        self.value_label.grid(row=0, column=1, sticky="ew", padx=(10, 14), pady=4)

        self.copy_button = ActionButton(
            self,
            text="Копировать",
            command=self.trigger_copy,
            variant="secondary",
            theme=self._theme,
            fonts=self._fonts,
            takefocus=0,
            padx=10,
            pady=2,
        )
        self.copy_button.grid(row=0, column=2, sticky="e", pady=3)

        self.divider: tk.Frame | None = None
        if show_divider:
            self.divider = tk.Frame(self, bg=self._theme["divider"], height=1)
            self.divider.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(1, 0))

        for w in (self, self.text_label, self.value_label):
            w.bind("<Enter>", self._on_enter, add="+")
            w.bind("<Leave>", self._on_leave, add="+")

        self.value_label.bind("<Button-1>", lambda _e: self.trigger_copy(), add="+")
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        if self._flash_after_id is not None:
            try:
                self.after_cancel(self._flash_after_id)
            except tk.TclError:
                pass
            self._flash_after_id = None
        if self._btn_after_id is not None:
            try:
                self.after_cancel(self._btn_after_id)
            except tk.TclError:
                pass
            self._btn_after_id = None

    def _current_bg(self) -> str:
        if self._is_flashing:
            return self._theme["row_flash_bg"]
        if self._is_hovered:
            return self._theme["surface_alt"]
        return self._theme[self._bg_key]

    def _role_color(self) -> str:
        if self.value is None and not self.is_exempt:
            return self._theme["muted"]
        if self._role == "vat":
            return self._theme["vat"]
        if self._role == "advance":
            return self._theme["advance"]
        if self._role == "summary":
            return self._theme["summary"]
        if self._role == "muted":
            return self._theme["muted"]
        return self._theme["text"]

    def _refresh_colors(self) -> None:
        if not self.winfo_exists():
            return
        bg = self._current_bg()
        val_fg = self._role_color()

        self.configure(bg=bg)
        self.text_label.configure(
            bg=bg,
            fg=self._theme["text"] if self._is_bold else self._theme["muted"],
            font=self._fonts["ui_bold"] if self._is_bold else self._fonts["ui"],
        )
        self.value_label.configure(
            bg=bg,
            fg=val_fg,
            font=self._fonts["mono_bold"] if self._is_bold else self._fonts["mono"],
        )
        if self.divider is not None:
            self.divider.configure(bg=self._theme["divider"])

    def _on_enter(self, _event: tk.Event) -> None:
        self._is_hovered = True
        self._refresh_colors()

    def _on_leave(self, _event: tk.Event) -> None:
        self._is_hovered = False
        self._refresh_colors()

    def set_label(self, text: str) -> None:
        self.text_label.configure(text=text)

    def set_decimal_sep(self, decimal_sep: str) -> None:
        """Обновляет разделитель копеек (',' или '.') и перерисовывает текущую сумму."""
        sep = "," if decimal_sep != "." else "."
        if sep == self._decimal_sep:
            return
        self._decimal_sep = sep
        self._render_current_value()
        self._refresh_colors()

    def _render_current_value(self) -> None:
        if self.is_exempt:
            if self._role == "vat":
                if self.value is None or self.value == Decimal("0"):
                    self._formatted_text = "Без налога (НДС)"
                else:
                    self._formatted_text = "Без НДС"
            elif self.value is None or self.value == Decimal("0"):
                self._formatted_text = "Без НДС"
            else:
                self._formatted_text = self._safe_format_rub(self.value)
        elif self.value is None:
            self._formatted_text = "—"
        else:
            self._formatted_text = self._safe_format_rub(self.value)

        self.value_label.configure(text=self._formatted_text)

    def _safe_format_rub(self, val: Decimal) -> str:
        try:
            return format_rub(val, decimal_sep=self._decimal_sep)
        except (InvalidOperation, ValueError, TypeError):
            return "—"

    def set_value(
        self,
        value: Decimal | None,
        *,
        is_exempt: bool = False,
        role: str | None = None,
        label_text: str | None = None,
    ) -> None:
        if role is not None:
            self._role = role
        if label_text is not None:
            self.text_label.configure(text=label_text)

        self.value = value
        self.is_exempt = is_exempt
        self._render_current_value()
        self._refresh_colors()

    def clear_value(self, placeholder: str = "—") -> None:
        self.value = None
        self.is_exempt = False
        self._formatted_text = placeholder
        self.value_label.configure(text=placeholder)
        self._refresh_colors()

    def trigger_copy(self) -> None:
        if self.value is None and not self.is_exempt:
            return
        if self._on_copy is not None:
            self._on_copy(self.value, self.is_exempt, self._formatted_text)
        self.flash_copied()

    def flash_copied(self) -> None:
        if not self.winfo_exists():
            return
        if self._flash_after_id is not None:
            self.after_cancel(self._flash_after_id)
        if self._btn_after_id is not None:
            self.after_cancel(self._btn_after_id)

        self._is_flashing = True
        self._refresh_colors()
        self.copy_button.configure(text="✓ Скопировано")
        self.copy_button.set_fg_override(self._theme["vat"])

        self._flash_after_id = self.after(900, self._end_row_flash)
        self._btn_after_id = self.after(1200, self._end_button_flash)

    def _end_row_flash(self) -> None:
        self._flash_after_id = None
        if not self.winfo_exists():
            return
        self._is_flashing = False
        self._refresh_colors()

    def _end_button_flash(self) -> None:
        self._btn_after_id = None
        if not self.winfo_exists() or not self.copy_button.winfo_exists():
            return
        self.copy_button.configure(text="Копировать")
        self.copy_button.set_fg_override(None)

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        self.copy_button.apply_theme(theme, self._fonts)
        self._refresh_colors()


class ToastNotification(tk.Frame):
    """Неблокирующий внутриоконный тост с автоскрытием и опциональными кнопками действий."""

    def __init__(
        self,
        parent: tk.Misc,
        theme: dict[str, str] | None = None,
        fonts: dict[str, Any] | None = None,
        **kwargs: Any,
    ) -> None:
        self._theme = theme or THEMES["light"]
        self._fonts = fonts or resolve_fonts(parent)
        self._after_id: str | None = None
        self._kind = "info"
        self._action_buttons: list[ActionButton] = []

        super().__init__(
            parent,
            bg=self._theme["toast_bg"],
            highlightbackground=self._theme["border"],
            highlightthickness=1,
            **kwargs,
        )

        self._accent_bar = tk.Frame(self, bg=self._theme["primary"], width=4)
        self._accent_bar.pack(side="left", fill="y")

        self._body = tk.Frame(self, bg=self._theme["toast_bg"], padx=12, pady=10)
        self._body.pack(side="left", fill="both", expand=True)

        top = tk.Frame(self._body, bg=self._theme["toast_bg"])
        top.pack(fill="x")
        self._top_frame = top

        self._msg_label = tk.Label(
            top,
            text="",
            bg=self._theme["toast_bg"],
            fg=self._theme["toast_fg"],
            font=self._fonts["ui"],
            justify="left",
            wraplength=320,
            anchor="w",
        )
        self._msg_label.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self._close_btn = tk.Label(
            top,
            text="×",
            bg=self._theme["toast_bg"],
            fg=self._theme["header_sub"],
            font=self._fonts["ui_bold"],
            cursor="hand2",
            padx=4,
        )
        self._close_btn.pack(side="right", anchor="n")
        self._close_btn.bind("<Button-1>", lambda _e: self.hide())

        self._actions_frame = tk.Frame(self._body, bg=self._theme["toast_bg"])
        self.bind("<Destroy>", self._on_destroy, add="+")

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is not self:
            return
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None

    def _accent_color(self) -> str:
        if self._kind == "success":
            return self._theme["vat"]
        if self._kind == "error":
            return self._theme["danger"]
        return self._theme["primary"]

    def show(
        self,
        message: str,
        *,
        kind: str = "info",
        duration_ms: int = 3200,
        actions: Sequence[tuple[str, Callable[[], Any]]] | None = None,
    ) -> None:
        if not self.winfo_exists():
            return
        if self._after_id is not None:
            self.after_cancel(self._after_id)
            self._after_id = None

        self._kind = kind
        self._accent_bar.configure(bg=self._accent_color())
        self._msg_label.configure(text=message)

        for child in self._actions_frame.winfo_children():
            child.destroy()
        self._action_buttons.clear()

        if actions:
            for btn_text, callback in actions:
                def _wrapped(cb: Callable[[], Any] = callback) -> None:
                    self.hide()
                    cb()

                btn = ActionButton(
                    self._actions_frame,
                    text=btn_text,
                    command=_wrapped,
                    variant="secondary",
                    theme=self._theme,
                    fonts=self._fonts,
                    takefocus=0,
                    padx=8,
                    pady=2,
                )
                btn.pack(side="left", padx=(0, 6))
                self._action_buttons.append(btn)
            self._actions_frame.pack(fill="x", pady=(8, 0))
        elif self._actions_frame.winfo_manager():
            self._actions_frame.pack_forget()

        self.place(relx=1.0, rely=1.0, anchor="se", x=-16, y=-16)
        self.lift()

        if duration_ms > 0:
            self._after_id = self.after(duration_ms, self.hide)

    def hide(self) -> None:
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except tk.TclError:
                pass
            self._after_id = None
        if self.winfo_exists():
            self.place_forget()

    def apply_theme(
        self,
        theme: dict[str, str],
        fonts: dict[str, Any] | None = None,
    ) -> None:
        self._theme = theme
        if fonts is not None:
            self._fonts = fonts
        bg = theme["toast_bg"]
        self.configure(bg=bg, highlightbackground=theme["border"])
        self._accent_bar.configure(bg=self._accent_color())
        self._body.configure(bg=bg)
        self._top_frame.configure(bg=bg)
        self._msg_label.configure(bg=bg, fg=theme["toast_fg"], font=self._fonts["ui"])
        self._close_btn.configure(bg=bg, fg=theme["header_sub"], font=self._fonts["ui_bold"])
        self._actions_frame.configure(bg=bg)
        for btn in self._action_buttons:
            btn.apply_theme(theme, self._fonts)
