"""
Custom exception hierarchy for the Carting & Transport Billing System.

Provides structured, user-friendly error messages with optional context details
and actionable resolution hints so the UI never exposes raw Python tracebacks.
"""

from __future__ import annotations

from typing import Optional


class BillingSystemError(Exception):
    """Base exception for all domain-specific errors in the billing workflow."""

    def __init__(
        self,
        message: str,
        *,
        details: Optional[str] = None,
        hint: Optional[str] = None,
    ) -> None:
        self.message = message.strip()
        self.details = details.strip() if details else None
        self.hint = hint.strip() if hint else None
        super().__init__(self.format_user_message())

    def format_user_message(self) -> str:
        """Return a clean, readable error string suitable for Streamlit alerts."""
        parts = [self.message]
        if self.details:
            parts.append(f"Details: {self.details}")
        if self.hint:
            parts.append(f"How to fix: {self.hint}")
        return "\n".join(parts)


class InvalidInputFileError(BillingSystemError):
    """Raised when an uploaded Excel file is corrupt, empty, or missing required sheets/columns."""

    def __init__(
        self,
        message: str,
        *,
        file_name: Optional[str] = None,
        sheet_name: Optional[str] = None,
        missing_columns: Optional[list[str]] = None,
        hint: Optional[str] = None,
    ) -> None:
        self.file_name = file_name
        self.sheet_name = sheet_name
        self.missing_columns = missing_columns or []

        detail_items: list[str] = []
        if file_name:
            detail_items.append(f"File = '{file_name}'")
        if sheet_name:
            detail_items.append(f"Sheet = '{sheet_name}'")
        if self.missing_columns:
            cols = ", ".join(self.missing_columns)
            detail_items.append(f"Missing columns = [{cols}]")

        details = " | ".join(detail_items) if detail_items else None
        default_hint = (
            "Please check the Excel file structure and ensure all required sheets and column headers match the standard format."
        )
        super().__init__(message, details=details, hint=hint or default_hint)


class RouteConfigMismatchError(BillingSystemError):
    """Raised when a weight file name or Daily_Log route is missing from Route_Config."""

    def __init__(
        self,
        message: str,
        *,
        unmatched_routes: Optional[list[str]] = None,
        source_name: Optional[str] = None,
        hint: Optional[str] = None,
    ) -> None:
        self.unmatched_routes = unmatched_routes or []
        self.source_name = source_name

        detail_items: list[str] = []
        if source_name:
            detail_items.append(f"Source = '{source_name}'")
        if self.unmatched_routes:
            routes = ", ".join(self.unmatched_routes)
            detail_items.append(f"Unmatched Route(s) = [{routes}]")

        details = " | ".join(detail_items) if detail_items else None
        default_hint = (
            "Add the exact route name (with Per_Ton_Rate and Diesel_Rate) in the 'Route_Config' sheet, or fix the spelling."
        )
        super().__init__(message, details=details, hint=hint or default_hint)


class BillGenerationError(BillingSystemError):
    """Raised when an unexpected issue occurs while building Excel sheets or formulas."""

    def __init__(
        self,
        message: str,
        *,
        vehicle_no: Optional[str] = None,
        route_name: Optional[str] = None,
        hint: Optional[str] = None,
    ) -> None:
        self.vehicle_no = vehicle_no
        self.route_name = route_name

        detail_items: list[str] = []
        if vehicle_no:
            detail_items.append(f"Vehicle = '{vehicle_no}'")
        if route_name:
            detail_items.append(f"Route = '{route_name}'")

        details = " | ".join(detail_items) if detail_items else None
        default_hint = (
            "Verify that numeric fields (Weight, Diesel, Rate, Advance) do not contain invalid text characters."
        )
        super().__init__(message, details=details, hint=hint or default_hint)