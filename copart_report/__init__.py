"""Coparticipacao report generator."""

from .analysis import analyze_coparticipation
from .excel_report import save_excel_report

__all__ = ["analyze_coparticipation", "save_excel_report"]
