import os
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

DATA_FILE = "budget_data.xlsx"

HEADER_FILL = PatternFill("solid", start_color="2E4057")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial", size=10)
INCOME_FILL = PatternFill("solid", start_color="D4EDDA")
EXPENSE_FILL = PatternFill("solid", start_color="F8D7DA")
ALT_FILL = PatternFill("solid", start_color="F8F9FA")
TOTAL_FILL = PatternFill("solid", start_color="FFF3CD")
TOTAL_FONT = Font(bold=True, name="Arial", size=10)
BORDER = Border(
    left=Side(style='thin', color='CCCCCC'),
    right=Side(style='thin', color='CCCCCC'),
    top=Side(style='thin', color='CCCCCC'),
    bottom=Side(style='thin', color='CCCCCC')
)
CENTER = Alignment(horizontal='center', vertical='center')
LEFT = Alignment(horizontal='left', vertical='center')

COLUMNS = ["Дата", "Время", "Кто", "Сумма", "Описание", "Категория"]
COL_WIDTHS = [12, 8, 15, 12, 35, 22]

class ExcelManager:
    def __init__(self):
        self.filepath = DATA_FILE
        self._init_workbook()

    def _init_workbook(self):
        if not os.path.exists(self.filepath):
            wb = Workbook()
            # Remove default sheet
            wb.remove(wb.active)
            self._create_summary_sheet(wb)
            wb.save(self.filepath)

    def _get_month_sheet_name(self, date_str: str = None) -> str:
        if date_str:
            dt = datetime.strptime(date_str, "%d.%m.%Y")
        else:
            dt = datetime.now()
        months_ru = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                     "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
        return f"{months_ru[dt.month - 1]} {dt.year}"

    def _create_summary_sheet(self, wb: Workbook):
        ws = wb.create_sheet("📈 Сводка", 0)
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 15

        title_font = Font(bold=True, size=14, color="2E4057", name="Arial")
        ws['A1'] = "💰 Семейный Бюджет"
        ws['A1'].font = title_font
        ws['A1'].alignment = LEFT
        ws.row_dimensions[1].height = 30
        ws.merge_cells('A1:D1')

        ws['A3'] = "Этот файл содержит учёт всех доходов и расходов."
        ws['A3'].font = Font(italic=True, color="666666", name="Arial")
        ws.merge_cells('A3:D3')
        ws['A4'] = "Каждый месяц — отдельный лист."
        ws['A4'].font = Font(italic=True, color="666666", name="Arial")
        ws.merge_cells('A4:D4')

    def _get_or_create_month_sheet(self, wb: Workbook, sheet_name: str):
        if sheet_name in wb.sheetnames:
            return wb[sheet_name]
        
        ws = wb.create_sheet(sheet_name)
        
        # Write headers
        for col_idx, (col_name, width) in enumerate(zip(COLUMNS, COL_WIDTHS), 1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = CENTER
            cell.border = BORDER
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        
        ws.row_dimensions[1].height = 22
        ws.freeze_panes = 'A2'
        return ws

    def add_record(self, record: dict):
        wb = load_workbook(self.filepath)
        sheet_name = self._get_month_sheet_name(record['date'])
        ws = self._get_or_create_month_sheet(wb, sheet_name)
        
        # Find next row
        next_row = ws.max_row + 1
        if next_row == 2 and ws['A2'].value is None:
            next_row = 2
        
        values = [
            record['date'],
            record['time'],
            record['user'],
            record['amount'],
            record['description'],
            record['category']
        ]
        
        is_income = record['amount'] > 0
        row_fill = INCOME_FILL if is_income else (EXPENSE_FILL if next_row % 2 == 0 else ALT_FILL)
        
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row=next_row, column=col_idx, value=value)
            cell.border = BORDER
            cell.fill = row_fill
            cell.font = Font(name="Arial", size=10)
            if col_idx == 4:  # Amount column
                cell.alignment = CENTER
                if is_income:
                    cell.font = Font(name="Arial", size=10, bold=True, color="155724")
                    cell.number_format = '+#,##0.00'
                else:
                    cell.font = Font(name="Arial", size=10, color="721C24")
                    cell.number_format = '#,##0.00'
            elif col_idx in [1, 2]:
                cell.alignment = CENTER
            else:
                cell.alignment = LEFT
        
        # Add totals row below
        self._update_totals_row(ws)
        
        wb.save(self.filepath)

    def _update_totals_row(self, ws):
        last_data_row = ws.max_row
        
        # Check if last row is totals row
        if ws.cell(row=last_data_row, column=1).value == "ИТОГО":
            last_data_row -= 1
        
        totals_row = last_data_row + 1
        
        ws.cell(row=totals_row, column=1, value="ИТОГО").font = TOTAL_FONT
        ws.cell(row=totals_row, column=1).fill = TOTAL_FILL
        ws.cell(row=totals_row, column=1).alignment = CENTER
        ws.cell(row=totals_row, column=1).border = BORDER
        
        # Income
        income_formula = f'=SUMIF(D2:D{last_data_row},">0",D2:D{last_data_row})'
        income_cell = ws.cell(row=totals_row, column=2, value=income_formula)
        income_cell.font = Font(name="Arial", size=10, bold=True, color="155724")
        income_cell.fill = TOTAL_FILL
        income_cell.border = BORDER
        income_cell.alignment = CENTER
        income_cell.number_format = '+#,##0.00'
        ws.cell(row=totals_row, column=2).value = "Доходы ▲"
        
        # Actual income sum
        expense_formula = f'=SUMIF(D2:D{last_data_row},"<0",D2:D{last_data_row})'
        ws.cell(row=totals_row, column=3, value="Расходы ▼").font = Font(name="Arial", size=10, bold=True, color="721C24")
        ws.cell(row=totals_row, column=3).fill = TOTAL_FILL
        ws.cell(row=totals_row, column=3).border = BORDER
        ws.cell(row=totals_row, column=3).alignment = CENTER

        ws.cell(row=totals_row, column=4, value=f'=SUM(D2:D{last_data_row})').font = TOTAL_FONT
        ws.cell(row=totals_row, column=4).fill = TOTAL_FILL
        ws.cell(row=totals_row, column=4).border = BORDER
        ws.cell(row=totals_row, column=4).alignment = CENTER
        ws.cell(row=totals_row, column=4).number_format = '#,##0.00'

        ws.cell(row=totals_row, column=5, value="← Баланс").font = Font(name="Arial", size=10, italic=True, color="666666")
        ws.cell(row=totals_row, column=5).fill = TOTAL_FILL
        ws.cell(row=totals_row, column=5).border = BORDER

        for col in range(1, len(COLUMNS) + 1):
            ws.cell(row=totals_row, column=col).fill = TOTAL_FILL

    def get_stats(self, period: str = "month") -> str:
        if not os.path.exists(self.filepath):
            return "📭 Записей пока нет."
        
        wb = load_workbook(self.filepath, data_only=True)
        now = datetime.now()
        
        if period == "week":
            start_date = now - timedelta(days=now.weekday())
            period_name = "эту неделю"
        else:
            start_date = now.replace(day=1)
            period_name = "этот месяц"
        
        start_date = start_date.replace(hour=0, minute=0, second=0, microsecond=0)
        
        records = []
        sheet_name = self._get_month_sheet_name()
        
        # Also check previous sheet for week spanning months
        sheets_to_check = [sheet_name]
        if period == "week" and start_date.month != now.month:
            prev_sheet = self._get_month_sheet_name(start_date.strftime("%d.%m.%Y"))
            sheets_to_check.append(prev_sheet)
        
        for sname in sheets_to_check:
            if sname not in wb.sheetnames:
                continue
            ws = wb[sname]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row[0] or row[0] == "ИТОГО":
                    continue
                try:
                    date_str = str(row[0])
                    dt = datetime.strptime(date_str, "%d.%m.%Y")
                    if dt >= start_date:
                        records.append({
                            "date": date_str,
                            "user": row[2],
                            "amount": float(row[3]) if row[3] else 0,
                            "description": row[4],
                            "category": row[5]
                        })
                except (ValueError, TypeError):
                    continue
        
        if not records:
            return f"📭 За {period_name} записей нет."
        
        total_income = sum(r['amount'] for r in records if r['amount'] > 0)
        total_expense = sum(r['amount'] for r in records if r['amount'] < 0)
        balance = total_income + total_expense
        
        # By category
        cat_totals = {}
        for r in records:
            cat = r['category'] or "📦 Другое"
            cat_totals[cat] = cat_totals.get(cat, 0) + r['amount']
        
        # By user
        user_totals = {}
        for r in records:
            u = r['user']
            if u not in user_totals:
                user_totals[u] = {'income': 0, 'expense': 0}
            if r['amount'] > 0:
                user_totals[u]['income'] += r['amount']
            else:
                user_totals[u]['expense'] += r['amount']
        
        lines = [f"📊 **Статистика за {period_name}**\n"]
        lines.append(f"✅ Доходы: +{total_income:,.0f}")
        lines.append(f"💸 Расходы: {total_expense:,.0f}")
        balance_emoji = "🟢" if balance >= 0 else "🔴"
        lines.append(f"{balance_emoji} Баланс: {'+' if balance >= 0 else ''}{balance:,.0f}\n")
        
        lines.append("**По категориям (расходы):**")
        expenses_by_cat = {k: v for k, v in cat_totals.items() if v < 0}
        for cat, amount in sorted(expenses_by_cat.items(), key=lambda x: x[1]):
            lines.append(f"  {cat}: {amount:,.0f}")
        
        if len(user_totals) > 1:
            lines.append("\n**По участникам:**")
            for user, data in user_totals.items():
                lines.append(f"  👤 {user}: расходы {data['expense']:,.0f}")
        
        lines.append(f"\n📝 Всего записей: {len(records)}")
        
        return "\n".join(lines)

    def get_export_path(self) -> str:
        return self.filepath if os.path.exists(self.filepath) else None
