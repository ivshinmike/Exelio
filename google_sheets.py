"""
Публичный вход для работы с Google Таблицами.
Реализация — в `google_sheets_crud.py`.
"""

from google_sheets_crud import GoogleSheetsCRUD, SheetsAuthConfig, _load_dotenv

load_dotenv = _load_dotenv

__all__ = ["GoogleSheetsCRUD", "SheetsAuthConfig", "load_dotenv"]
