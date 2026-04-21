"""
Простое десктоп-приложение: форма параметров → симуляция случайных строк отчёта
→ запись на новый лист Google Таблицы с оформлением (заголовки, объединения, границы).

Требуется .env как в google_sheets_crud.py (GOOGLE_SHEETS_SPREADSHEET_ID, ключ сервисного аккаунта).
"""
from __future__ import annotations

import os
import random
import string
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import tkinter as tk
from tkinter import messagebox, ttk

from google_sheets import GoogleSheetsCRUD, SheetsAuthConfig, load_dotenv


def _parse_date(s: str) -> date:
    s = s.strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError("Ожидается дата в формате ГГГГ-ММ-ДД или ДД.ММ.ГГГГ")


def _sheet_title_safe(dt: datetime) -> str:
    base = f"Отчёт_{dt.strftime('%Y%m%d_%H%M%S')}"
    return base[:99]


def _rand_id() -> str:
    return "".join(random.choices(string.ascii_uppercase + string.digits, k=6))


@dataclass(frozen=True)
class ReportParams:
    date_from: date
    date_to: date
    department: str
    report_type: str
    operator_name: str
    currency: str


def _simulate_rows(n: int) -> list[list[Any]]:
    categories = ("Онлайн", "Розница", "Опт", "B2B", "Сервис")
    rows: list[list[Any]] = []
    for i in range(1, n + 1):
        cat = random.choice(categories)
        qty = random.randint(5, 500)
        price = round(random.uniform(120, 9800), 2)
        revenue = round(qty * price * random.uniform(0.85, 1.12), 2)
        margin = round(revenue * random.uniform(0.08, 0.35), 2)
        rows.append(
            [
                i,
                f"SKU-{_rand_id()}",
                cat,
                qty,
                price,
                revenue,
                margin,
                f"{random.randint(92, 100)}%",
            ]
        )
    return rows


def _build_values_grid(p: ReportParams, data_rows: list[list[Any]]) -> tuple[list[list[Any]], dict[str, int]]:
    """Returns (values, layout indices as row numbers 0-based)."""
    title = "Сводный отчёт (демо-данные)"
    subtitle = "Симуляция: показатели сгенерированы случайно для проверки макета и выгрузки."
    period = f"{p.date_from.isoformat()} — {p.date_to.isoformat()}"
    now = datetime.now().strftime("%Y-%m-%d %H:%M")

    header = ["№", "Артикул", "Канал", "Кол-во", "Цена", "Выручка", "Маржа", "Качество"]

    total_qty = 0
    total_rev = 0.0
    total_mar = 0.0
    for r in data_rows:
        total_qty += int(r[3])
        total_rev += float(r[5])
        total_mar += float(r[6])

    total_row = [
        "ИТОГО",
        "",
        "",
        total_qty,
        "",
        round(total_rev, 2),
        round(total_mar, 2),
        "",
    ]

    values: list[list[Any]] = []
    values.append([title] + [""] * 7)
    values.append([subtitle] + [""] * 7)
    values.append([""] * 8)
    values.append(["Период", period, "", "", "Сформировано", now, "", ""])
    values.append(
        [
            "Подразделение",
            p.department,
            "Тип отчёта",
            p.report_type,
            "Оператор",
            p.operator_name,
            "Валюта",
            p.currency,
        ]
    )
    values.append([""] * 8)
    layout = {
        "title_row": 0,
        "subtitle_row": 1,
        "header_row": len(values),
    }
    values.append(header)
    layout["data_start"] = len(values)
    values.extend(data_rows)
    layout["data_end"] = len(values) - 1
    values.append(total_row)
    layout["total_row"] = len(values) - 1
    return values, layout


def _color(r: float, g: float, b: float) -> dict[str, float]:
    return {"red": r, "green": g, "blue": b, "alpha": 1.0}


def _formatting_requests(sheet_id: int, layout: dict[str, int]) -> list[dict[str, Any]]:
    last_row = layout["total_row"] + 1
    ncols = 8

    def grid(r0: int, r1: int, c0: int, c1: int) -> dict[str, Any]:
        return {
            "sheetId": sheet_id,
            "startRowIndex": r0,
            "endRowIndex": r1,
            "startColumnIndex": c0,
            "endColumnIndex": c1,
        }

    reqs: list[dict[str, Any]] = []

    # Column widths
    widths = [52, 110, 120, 72, 88, 110, 100, 88]
    for i, px in enumerate(widths):
        reqs.append(
            {
                "updateDimensionProperties": {
                    "range": {
                        "sheetId": sheet_id,
                        "dimension": "COLUMNS",
                        "startIndex": i,
                        "endIndex": i + 1,
                    },
                    "properties": {"pixelSize": px},
                    "fields": "pixelSize",
                }
            }
        )

    # Merges: title & subtitle
    reqs.append(
        {
            "mergeCells": {
                "range": grid(layout["title_row"], layout["title_row"] + 1, 0, ncols),
                "mergeType": "MERGE_ALL",
            }
        }
    )
    reqs.append(
        {
            "mergeCells": {
                "range": grid(layout["subtitle_row"], layout["subtitle_row"] + 1, 0, ncols),
                "mergeType": "MERGE_ALL",
            }
        }
    )

    # Title style
    reqs.append(
        {
            "repeatCell": {
                "range": grid(layout["title_row"], layout["title_row"] + 1, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {"bold": True, "fontSize": 16, "foregroundColor": _color(0.15, 0.22, 0.38)},
                        "backgroundColor": _color(0.93, 0.95, 1.0),
                    }
                },
                "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment,textFormat,backgroundColor)",
            }
        }
    )

    # Subtitle style
    reqs.append(
        {
            "repeatCell": {
                "range": grid(layout["subtitle_row"], layout["subtitle_row"] + 1, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "horizontalAlignment": "CENTER",
                        "wrapStrategy": "WRAP",
                        "textFormat": {"fontSize": 10, "foregroundColor": _color(0.25, 0.3, 0.35)},
                        "backgroundColor": _color(0.97, 0.98, 1.0),
                    }
                },
                "fields": "userEnteredFormat(horizontalAlignment,wrapStrategy,textFormat,backgroundColor)",
            }
        }
    )

    # Meta rows (period block)
    reqs.append(
        {
            "repeatCell": {
                "range": grid(3, 5, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {"fontSize": 10},
                    }
                },
                "fields": "userEnteredFormat(verticalAlignment,textFormat)",
            }
        }
    )

    # Bold labels in meta rows (columns A, C, E, G)
    for c in (0, 2, 4, 6):
        reqs.append(
            {
                "repeatCell": {
                    "range": grid(4, 5, c, c + 1),
                    "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
                    "fields": "userEnteredFormat.textFormat.bold",
                }
            }
        )
    reqs.append(
        {
            "repeatCell": {
                "range": grid(3, 4, 0, 1),
                "cell": {"userEnteredFormat": {"textFormat": {"bold": True}}},
                "fields": "userEnteredFormat.textFormat.bold",
            }
        }
    )

    hr = layout["header_row"]
    reqs.append(
        {
            "repeatCell": {
                "range": grid(hr, hr + 1, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {"bold": True, "foregroundColor": _color(1, 1, 1)},
                        "backgroundColor": _color(0.18, 0.35, 0.58),
                    }
                },
                "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment,textFormat,backgroundColor)",
            }
        }
    )

    # Data zebra + align
    dr0, dr1 = layout["data_start"], layout["data_end"] + 1
    reqs.append(
        {
            "repeatCell": {
                "range": grid(dr0, dr1, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {"fontSize": 10},
                    }
                },
                "fields": "userEnteredFormat(verticalAlignment,textFormat)",
            }
        }
    )
    for r in range(dr0, dr1):
        bg = _color(0.99, 0.99, 1.0) if (r - dr0) % 2 == 0 else _color(0.96, 0.97, 1.0)
        reqs.append(
            {
                "repeatCell": {
                    "range": grid(r, r + 1, 0, ncols),
                    "cell": {"userEnteredFormat": {"backgroundColor": bg}},
                    "fields": "userEnteredFormat.backgroundColor",
                }
            }
        )

    # Number formats for table body
    reqs.append(
        {
            "repeatCell": {
                "range": grid(dr0, dr1, 3, 4),
                "cell": {"userEnteredFormat": {"numberFormat": {"type": "NUMBER", "pattern": "#,##0"}}},
                "fields": "userEnteredFormat.numberFormat",
            }
        }
    )
    reqs.append(
        {
            "repeatCell": {
                "range": grid(dr0, dr1, 4, 7),
                "cell": {"userEnteredFormat": {"numberFormat": {"type": "NUMBER", "pattern": "#,##0.00"}}},
                "fields": "userEnteredFormat.numberFormat",
            }
        }
    )

    tr = layout["total_row"]
    reqs.append(
        {
            "repeatCell": {
                "range": grid(tr, tr + 1, 0, ncols),
                "cell": {
                    "userEnteredFormat": {
                        "horizontalAlignment": "CENTER",
                        "verticalAlignment": "MIDDLE",
                        "textFormat": {"bold": True, "fontSize": 11},
                        "backgroundColor": _color(0.9, 0.93, 1.0),
                    }
                },
                "fields": "userEnteredFormat(horizontalAlignment,verticalAlignment,textFormat,backgroundColor)",
            }
        }
    )
    reqs.append(
        {
            "repeatCell": {
                "range": grid(tr, tr + 1, 3, 4),
                "cell": {"userEnteredFormat": {"numberFormat": {"type": "NUMBER", "pattern": "#,##0"}}},
                "fields": "userEnteredFormat.numberFormat",
            }
        }
    )
    reqs.append(
        {
            "repeatCell": {
                "range": grid(tr, tr + 1, 5, 7),
                "cell": {"userEnteredFormat": {"numberFormat": {"type": "NUMBER", "pattern": "#,##0.00"}}},
                "fields": "userEnteredFormat.numberFormat",
            }
        }
    )

    border = {
        "style": "SOLID",
        "width": 1,
        "color": _color(0.75, 0.78, 0.86),
    }
    reqs.append(
        {
            "updateBorders": {
                "range": grid(hr, last_row, 0, ncols),
                "top": border,
                "bottom": border,
                "left": border,
                "right": border,
                "innerHorizontal": border,
                "innerVertical": border,
            }
        }
    )

    frozen = min(7, last_row)
    if frozen > 0:
        reqs.append(
            {
                "updateSheetProperties": {
                    "properties": {
                        "sheetId": sheet_id,
                        "gridProperties": {"frozenRowCount": frozen},
                    },
                    "fields": "gridProperties.frozenRowCount",
                }
            }
        )

    return reqs


class ReportApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Симулятор отчёта → Google Таблица")
        self.geometry("560x420")
        self.minsize(520, 380)

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="Параметры отчёта", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")

        ttk.Label(frm, text="Дата «с»").grid(row=1, column=0, sticky="w", padx=10, pady=6)
        self.var_from = tk.StringVar(value=date.today().replace(day=1).isoformat())
        ttk.Entry(frm, textvariable=self.var_from, width=28).grid(row=1, column=1, sticky="ew", padx=10, pady=6)

        ttk.Label(frm, text="Дата «по»").grid(row=2, column=0, sticky="w", padx=10, pady=6)
        self.var_to = tk.StringVar(value=date.today().isoformat())
        ttk.Entry(frm, textvariable=self.var_to, width=28).grid(row=2, column=1, sticky="ew", padx=10, pady=6)

        ttk.Label(frm, text="Подразделение").grid(row=3, column=0, sticky="w", padx=10, pady=6)
        self.var_dept = tk.StringVar()
        self.cb_dept = ttk.Combobox(
            frm,
            textvariable=self.var_dept,
            values=("Москва — центр", "СПб — север", "Казань — регион", "Екатеринбург — Урал"),
            width=34,
            state="readonly",
        )
        self.cb_dept.grid(row=3, column=1, sticky="ew", padx=10, pady=6)
        self.cb_dept.current(0)

        ttk.Label(frm, text="Тип отчёта").grid(row=4, column=0, sticky="w", padx=10, pady=6)
        self.var_rtype = tk.StringVar()
        self.cb_rtype = ttk.Combobox(
            frm,
            textvariable=self.var_rtype,
            values=("Продажи", "Выполнение плана", "Маржинальность", "Склад / оборачиваемость"),
            width=34,
            state="readonly",
        )
        self.cb_rtype.grid(row=4, column=1, sticky="ew", padx=10, pady=6)
        self.cb_rtype.current(0)

        ttk.Label(frm, text="ФИО оператора").grid(row=5, column=0, sticky="w", padx=10, pady=6)
        self.var_operator = tk.StringVar(value="Иванов И.И.")
        ttk.Entry(frm, textvariable=self.var_operator, width=28).grid(row=5, column=1, sticky="ew", padx=10, pady=6)

        ttk.Label(frm, text="Валюта").grid(row=6, column=0, sticky="w", padx=10, pady=6)
        self.var_currency = tk.StringVar(value="RUB")
        ttk.Entry(frm, textvariable=self.var_currency, width=28).grid(row=6, column=1, sticky="ew", padx=10, pady=6)

        ttk.Label(frm, text="Строк таблицы (случайные)").grid(row=7, column=0, sticky="w", padx=10, pady=6)
        self.var_rows = tk.IntVar(value=12)
        sp = ttk.Spinbox(frm, from_=5, to=40, textvariable=self.var_rows, width=10)
        sp.grid(row=7, column=1, sticky="w", padx=10, pady=6)

        self.btn = ttk.Button(frm, text="Сгенерировать и записать в Google Sheets", command=self._on_submit)
        self.btn.grid(row=8, column=0, columnspan=2, pady=16)

        self.status = tk.StringVar(value="Укажите даты и нажмите кнопку.")
        ttk.Label(frm, textvariable=self.status, wraplength=500).grid(row=9, column=0, columnspan=2, sticky="w")

        frm.columnconfigure(1, weight=1)

    def _on_submit(self) -> None:
        try:
            d0 = _parse_date(self.var_from.get())
            d1 = _parse_date(self.var_to.get())
        except ValueError as e:
            messagebox.showerror("Дата", str(e))
            return
        if d1 < d0:
            messagebox.showerror("Дата", "Дата «по» не может быть раньше даты «с».")
            return

        dept = (self.var_dept.get() or "").strip()
        rtype = (self.var_rtype.get() or "").strip()
        op = (self.var_operator.get() or "").strip() or "—"
        cur = (self.var_currency.get() or "RUB").strip().upper()
        n = int(self.var_rows.get())

        params = ReportParams(date_from=d0, date_to=d1, department=dept, report_type=rtype, operator_name=op, currency=cur)

        load_dotenv(Path(".env"))

        spreadsheet_id = os.getenv("GOOGLE_SHEETS_SPREADSHEET_ID", "").strip()
        if not spreadsheet_id:
            messagebox.showerror("Конфиг", "В .env не задан GOOGLE_SHEETS_SPREADSHEET_ID.")
            return
        key_path = Path(os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "exel-factory-7a043ffb9032.json")).resolve()
        if not key_path.exists():
            messagebox.showerror("Конфиг", f"Файл ключа не найден: {key_path}")
            return

        self.btn.state(["disabled"])
        self.status.set("Запись в таблицу…")
        self.update_idletasks()

        try:
            client = GoogleSheetsCRUD(
                spreadsheet_id=spreadsheet_id,
                auth=SheetsAuthConfig(service_account_file=key_path),
                default_sheet_name=None,
            )
            data = _simulate_rows(n)
            values, layout = _build_values_grid(params, data)

            title = _sheet_title_safe(datetime.now())
            # Escape single quotes in sheet name for A1 (none in our title)
            sheet_id = client.add_sheet(title)

            quoted = title.replace("'", "''")
            range_a1 = f"'{quoted}'!A1:H{len(values)}"
            client.update_values(range_a1, values, value_input_option="USER_ENTERED")

            reqs = _formatting_requests(sheet_id, layout)
            client.batch_update_spreadsheet(reqs)

            url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit#gid={sheet_id}"
            self.status.set(f"Готово. Лист «{title}» создан. Откройте таблицу в браузере.")
            messagebox.showinfo("Готово", f"Отчёт записан на лист:\n{title}\n\nСсылка скопируется в буфер (если доступен).")
            try:
                self.clipboard_clear()
                self.clipboard_append(url)
            except tk.TclError:
                pass
        except Exception as e:  # noqa: BLE001 — показать пользователю текст API
            messagebox.showerror("Ошибка", str(e))
            self.status.set("Ошибка при записи. Проверьте доступ сервисного аккаунта к таблице.")
        finally:
            self.btn.state(["!disabled"])


def main() -> None:
    app = ReportApp()
    app.mainloop()


if __name__ == "__main__":
    main()
