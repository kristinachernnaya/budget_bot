import os
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DATA_FILE = "budget_data.xlsx"

EXPENSE_COLS = [
    "🛒 Продукты",
    "🍕 Рестораны",
    "🛋️ Коммуналку",
    "🏎️ Машина",
    "🏠 Для дома",
    "💊 Аптека",
    "👠 Кристина",
    "🐶 Кейси",
    "👗 Одежда",
    "🎉 Развлечения",
    "✈️ Путешествия",
    "📦 Другое",
]

HEADER_FILL = PatternFill("solid", start_color="2E4057")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
DATE_FILL = PatternFill("solid", start_color="F0F4F8")
DATE_FONT = Font(name="Arial", size=10, bold=True)
TOTAL_FILL = PatternFill("solid", start_color="FFF3CD")
TOTAL_FONT = Font(bold=True, name="Arial", size=10)
INCOME_FILL = PatternFill("solid", start_color="D4EDDA")
BORDER = Border(
    left=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),
    bottom=Side(style='thin', color='CCCCCC')
)
CENTER = Alignment(horizontal='center', vertical='center')

class ExcelManager:
    def __init__(self):
        self.filepath = DATA_FILE
        self._init_workbook()

    def _month_name(self, dt=None):
        months_ru = ["Январь","Февраль","Март","Апрель","Май","Июнь",
                     "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"]
        if dt is None:
            dt = datetime.now()
        elif isinstance(dt, str):
            dt = datetime.strptime(dt, "%d.%m.%Y")
        return f"{months_ru[dt.month-1]} {dt.year}"

    def _init_workbook(self):
        if not os.path.exists(self.filepath):
            wb = Workbook()
            wb.remove(wb.active)
            ws = wb.create_sheet("📈 Сводка", 0)
            ws['A1'] = "💰 Семейный Бюджет — Кристина & Костя"
            ws['A1'].font = Font(bold=True, size=14, color="2E4057", name="Arial")
            ws.merge_cells('A1:F1')
            ws['A3'] = "Данные вводятся через Telegram-бот. Каждый месяц — отдельный лист."
            ws['A3'].font = Font(italic=True, color="666666", name="Arial")
            ws.column_dimensions['A'].width = 30
            wb.save(self.filepath)

    def _setup_sheet(self, wb, sheet_name):
        ws = wb.create_sheet(sheet_name)
        # Row 1 summary
        for lbl, col in [("Баланс", 'B'), ("Доходы", 'E'), ("Расходы", 'H')]:
            pass
        ws['A1'] = "Баланс"; ws['B1'] = 0
        ws['D1'] = "Доходы"; ws['E1'] = 0
        ws['G1'] = "Расходы"; ws['H1'] = 0
        ws['A1'].font = Font(bold=True, name="Arial", size=11)
        ws['D1'].font = Font(bold=True, name="Arial", size=11)
        ws['G1'].font = Font(bold=True, name="Arial", size=11)
        ws.row_dimensions[1].height = 22

        # Row 3 headers
        headers = ["🗓️ Дата"] + EXPENSE_COLS + ["Всего 📌", "Кто", "Описание"]
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=3, column=ci, value=h)
            c.font = HEADER_FONT; c.fill = HEADER_FILL
            c.alignment = CENTER; c.border = BORDER
        widths = [12] + [13]*len(EXPENSE_COLS) + [13, 14, 35]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A4'
        ws.row_dimensions[3].height = 22
        return ws

    def _get_or_create(self, wb, sheet_name):
        if sheet_name in wb.sheetnames:
            return wb[sheet_name]
        return self._setup_sheet(wb, sheet_name)

    def _cat_col(self, category):
        for i, col in enumerate(EXPENSE_COLS, 2):
            if col == category:
                return i
        return len(EXPENSE_COLS) + 1  # Другое

    def add_record(self, record):
        wb = load_workbook(self.filepath)
        sheet_name = self._month_name(record['date'])
        ws = self._get_or_create(wb, sheet_name)

        amount = record['amount']
        is_income = amount > 0

        if is_income:
            self._add_income(ws, record)
        else:
            self._add_expense(ws, record)

        self._recalc_totals(ws)
        wb.save(self.filepath)

    def _find_or_create_date_row(self, ws, date_str):
        for row in range(4, ws.max_row + 2):
            v = ws.cell(row=row, column=1).value
            if v == date_str:
                return row
            if v is None or v == "СУММА" or v == "──── ДОХОДЫ ────":
                c = ws.cell(row=row, column=1, value=date_str)
                c.font = DATE_FONT; c.fill = DATE_FILL
                c.alignment = CENTER; c.border = BORDER
                return row
        return ws.max_row + 1

    def _add_expense(self, ws, record):
        date_row = self._find_or_create_date_row(ws, record['date'])
        cat_col = self._cat_col(record['category'])
        existing = ws.cell(row=date_row, column=cat_col).value or 0
        new_val = abs(record['amount']) + existing
        c = ws.cell(row=date_row, column=cat_col, value=new_val)
        c.number_format = '#,##0'; c.alignment = CENTER; c.border = BORDER
        c.font = Font(name="Arial", size=10)

        total_col = len(EXPENSE_COLS) + 2
        who_col = total_col + 1
        desc_col = total_col + 2

        who_c = ws.cell(row=date_row, column=who_col)
        desc_c = ws.cell(row=date_row, column=desc_col)
        existing_who = who_c.value or ""
        if record['user'] not in existing_who:
            who_c.value = (existing_who + ", " + record['user']).strip(", ")
        existing_desc = desc_c.value or ""
        desc_c.value = (existing_desc + "; " + record['description']).strip("; ") if existing_desc else record['description']

        for ci in range(1, len(EXPENSE_COLS) + 4):
            ws.cell(row=date_row, column=ci).border = BORDER

    def _add_income(self, ws, record):
        inc_header_row = None
        for row in range(4, ws.max_row + 2):
            if ws.cell(row=row, column=1).value == "──── ДОХОДЫ ────":
                inc_header_row = row
                break
        if inc_header_row is None:
            inc_header_row = ws.max_row + 2
            c = ws.cell(row=inc_header_row, column=1, value="──── ДОХОДЫ ────")
            c.font = Font(bold=True, color="155724", name="Arial", size=11)
            c.fill = INCOME_FILL
            ws.merge_cells(f'A{inc_header_row}:D{inc_header_row}')

        next_row = inc_header_row + 1
        while ws.cell(row=next_row, column=1).value not in [None, "──── ДОХОДЫ ────"]:
            next_row += 1

        ws.cell(row=next_row, column=1, value=record['date']).font = Font(name="Arial", size=10)
        ws.cell(row=next_row, column=2, value=record['amount']).font = Font(bold=True, color="155724", name="Arial", size=10)
        ws.cell(row=next_row, column=2).number_format = '+#,##0'
        ws.cell(row=next_row, column=3, value=record['description']).font = Font(name="Arial", size=10)
        ws.cell(row=next_row, column=4, value=record['user']).font = Font(italic=True, name="Arial", size=10)
        for ci in range(1, 5):
            ws.cell(row=next_row, column=ci).fill = INCOME_FILL
            ws.cell(row=next_row, column=ci).border = BORDER
            ws.cell(row=next_row, column=ci).alignment = CENTER

    def _recalc_totals(self, ws):
        last_exp_row = 3
        for row in range(4, ws.max_row + 1):
            v = ws.cell(row=row, column=1).value
            if v in ["СУММА", "──── ДОХОДЫ ────"]:
                break
            if v is not None:
                last_exp_row = row

        total_row = last_exp_row + 1
        for ci in range(1, len(EXPENSE_COLS) + 4):
            ws.cell(row=total_row, column=ci).value = None
            ws.cell(row=total_row, column=ci).fill = TOTAL_FILL
            ws.cell(row=total_row, column=ci).border = BORDER

        ws.cell(row=total_row, column=1, value="СУММА")
        ws.cell(row=total_row, column=1).font = TOTAL_FONT
        ws.cell(row=total_row, column=1).alignment = CENTER

        grand_total = 0
        for ci in range(2, len(EXPENSE_COLS) + 2):
            s = sum(
                ws.cell(row=r, column=ci).value or 0
                for r in range(4, total_row)
                if isinstance(ws.cell(row=r, column=ci).value, (int, float))
            )
            if s:
                c = ws.cell(row=total_row, column=ci, value=s)
                c.font = TOTAL_FONT; c.number_format = '#,##0'; c.alignment = CENTER
                grand_total += s

        tc = len(EXPENSE_COLS) + 2
        c = ws.cell(row=total_row, column=tc, value=grand_total)
        c.font = TOTAL_FONT; c.number_format = '#,##0'; c.alignment = CENTER

        # Update income total
        total_income = 0
        for row in range(4, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == "──── ДОХОДЫ ────":
                for r2 in range(row+1, ws.max_row + 1):
                    v = ws.cell(row=r2, column=2).value
                    if isinstance(v, (int, float)):
                        total_income += v
                break

        ws['E1'] = total_income
        ws['H1'] = grand_total
        ws['B1'] = total_income - grand_total

    def get_stats(self, period="month"):
        if not os.path.exists(self.filepath):
            return "📭 Записей пока нет."
        wb = load_workbook(self.filepath, data_only=True)
        sheet_name = self._month_name()
        if sheet_name not in wb.sheetnames:
            return "📭 За этот месяц записей нет."
        ws = wb[sheet_name]

        cat_totals = {}
        grand_total = 0
        for ci, cat in enumerate(EXPENSE_COLS, 2):
            s = sum(
                ws.cell(row=r, column=ci).value or 0
                for r in range(4, ws.max_row + 1)
                if isinstance(ws.cell(row=r, column=ci).value, (int, float))
            )
            if s:
                cat_totals[cat] = s
                grand_total += s

        total_income = 0
        for row in range(4, ws.max_row + 1):
            if ws.cell(row=row, column=1).value == "──── ДОХОДЫ ────":
                for r2 in range(row+1, ws.max_row + 1):
                    v = ws.cell(row=r2, column=2).value
                    if isinstance(v, (int, float)):
                        total_income += v
                break

        now = datetime.now()
        months_ru = ["Январь","Февраль","Март","Апрель","Май","Июнь",
                     "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"]
        lines = [f"📊 **{months_ru[now.month-1]} {now.year}**\n"]
        if total_income:
            lines.append(f"✅ Доходы: +{total_income:,.0f}")
        lines.append(f"💸 Расходы: {grand_total:,.0f}")
        balance = total_income - grand_total
        emoji = "🟢" if balance >= 0 else "🔴"
        lines.append(f"{emoji} Баланс: {'+' if balance >= 0 else ''}{balance:,.0f}\n")
        if cat_totals:
            lines.append("**По категориям:**")
            for cat, amt in sorted(cat_totals.items(), key=lambda x: -x[1]):
                lines.append(f"  {cat}: {amt:,.0f}")
        return "\n".join(lines)

    def get_export_path(self):
        return self.filepath if os.path.exists(self.filepath) else None
