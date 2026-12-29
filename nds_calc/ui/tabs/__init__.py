# -*- coding: utf-8 -*-
"""Пакет вкладок пользовательского интерфейса Калькулятора НДС PRO."""

from .add_tab import AddTab
from .advance_tab import AdvanceTab
from .base import BaseTab, SegmentedToggle
from .compare_tab import CompareTab
from .estimate_tab import EstimateTab
from .extract_tab import ExtractTab
from .history_tab import HistoryTab
from .prepayment_tab import PrepaymentTab

__all__ = [
    "AddTab",
    "AdvanceTab",
    "BaseTab",
    "CompareTab",
    "EstimateTab",
    "ExtractTab",
    "HistoryTab",
    "PrepaymentTab",
    "SegmentedToggle",
]
