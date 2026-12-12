#!/usr/bin/env python3
"""お小遣い収支アプリの書き出しCSVを Excel ブック（お小遣い収支.xlsx）へ反映する。

使い方:
  python3 sync_to_excel.py お小遣い_明細.csv お小遣い_予算.csv
  （アプリの「Excel連携用に全データ書き出し」で得られる2つのCSVを指定）

動作:
  - 「明細」「予算」シートはCSVの全件で作り直す（CSVが常に全データなので差分管理は不要）。
  - 「月次集計」「カテゴリ別」シートは数式で集計する。無ければ作成し、有れば数式行だけ更新する。
  - ブックが無ければ新規作成する。ユーザーが追加したほかのシートは消さない。
"""

import argparse
import csv
import datetime as dt
import os
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_XLSX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "お小遣い収支.xlsx")

# アプリ（index.html）の CATEGORIES と同じ並び
EXPENSE_CATEGORIES = ["お菓子", "ゲーム", "漫画・本", "文房具", "食事", "交通費", "プレゼント", "その他"]

HEADER_FILL = PatternFill("solid", fgColor="1C7ED6")
HEADER_FONT = Font(bold=True, color="FFFFFF")
YEN_FORMAT = '#,##0"円"'
PCT_FORMAT = "0%"

ENTRY_HEADERS = ["ID", "日付", "種別", "カテゴリ", "金額", "メモ", "年月"]
BUDGET_HEADERS = ["年月", "予算"]
MONTH_HEADERS = ["年月", "収入", "支出", "残高", "予算", "予算残", "使用率"]
CATEGORY_HEADERS = ["年月"] + EXPENSE_CATEGORIES + ["支出合計"]

# 数式の参照範囲（行数の上限は十分大きく取る）
MAX_ROW = 20000


def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def parse_entries(rows):
    entries = []
    for r in rows:
        if not r.get("日付"):
            continue
        entries.append({
            "id": int(float(r["ID"])),
            "date": dt.datetime.strptime(r["日付"], "%Y-%m-%d").date(),
            "type": r["種別"],
            "category": r["カテゴリ"],
            "amount": int(float(r["金額"])),
            "memo": r.get("メモ", ""),
        })
    entries.sort(key=lambda e: (e["date"], e["id"]))
    return entries


def parse_budgets(rows):
    budgets = {}
    for r in rows:
        if not r.get("年月"):
            continue
        budgets[r["年月"]] = int(float(r["予算"]))
    return budgets


def header_row(ws, headers):
    ws.append(headers)
    for c in ws[1]:
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center")


def write_entries(wb, entries):
    if "明細" in wb.sheetnames:
        del wb["明細"]
    ws = wb.create_sheet("明細", 0)
    header_row(ws, ENTRY_HEADERS)
    for e in entries:
        n = ws.max_row + 1
        ws.append([e["id"], e["date"], e["type"], e["category"], e["amount"], e["memo"],
                   f'=TEXT(B{n},"yyyy-mm")'])
        ws.cell(row=n, column=2).number_format = "yyyy/mm/dd"
        ws.cell(row=n, column=5).number_format = YEN_FORMAT
    last = max(ws.max_row, 2)
    table = Table(displayName="tblEntries", ref=f"A1:G{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    for col, width in zip("ABCDEFG", [16, 12, 8, 12, 12, 24, 10]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"


def write_budgets(wb, budgets):
    if "予算" in wb.sheetnames:
        del wb["予算"]
    ws = wb.create_sheet("予算")
    header_row(ws, BUDGET_HEADERS)
    for ym in sorted(budgets):
        ws.append([ym, budgets[ym]])
        ws.cell(row=ws.max_row, column=2).number_format = YEN_FORMAT
    last = max(ws.max_row, 2)
    table = Table(displayName="tblBudgets", ref=f"A1:B{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(table)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 14
    ws.freeze_panes = "A2"


def months_in_use(entries, budgets):
    keys = {e["date"].strftime("%Y-%m") for e in entries} | set(budgets)
    today = dt.date.today().strftime("%Y-%m")
    keys.add(today)
    start, end = min(keys), max(keys)
    y, m = map(int, start.split("-"))
    out = []
    while True:
        ym = f"{y:04d}-{m:02d}"
        out.append(ym)
        if ym == end:
            break
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return out


def ensure_sheet(wb, title, headers):
    if title in wb.sheetnames:
        ws = wb[title]
        # 見出し行だけ揃え直し、データ行は下で上書きする
        for i, h in enumerate(headers, start=1):
            ws.cell(row=1, column=i, value=h)
        return ws
    ws = wb.create_sheet(title)
    header_row(ws, headers)
    ws.freeze_panes = "B2"
    return ws


def write_monthly(wb, months):
    ws = ensure_sheet(wb, "月次集計", MONTH_HEADERS)
    E = f"明細!$E$2:$E${MAX_ROW}"
    C = f"明細!$C$2:$C${MAX_ROW}"
    G = f"明細!$G$2:$G${MAX_ROW}"
    B = f"予算!$B$2:$B${MAX_ROW}"
    A = f"予算!$A$2:$A${MAX_ROW}"
    for i, ym in enumerate(months, start=2):
        ws.cell(row=i, column=1, value=ym)
        ws.cell(row=i, column=2, value=f'=SUMIFS({E},{G},A{i},{C},"収入")')
        ws.cell(row=i, column=3, value=f'=SUMIFS({E},{G},A{i},{C},"支出")')
        ws.cell(row=i, column=4, value=f"=B{i}-C{i}")
        ws.cell(row=i, column=5, value=f"=SUMIFS({B},{A},A{i})")
        ws.cell(row=i, column=6, value=f'=IF(E{i}>0,E{i}-C{i},"")')
        ws.cell(row=i, column=7, value=f'=IF(E{i}>0,C{i}/E{i},"")')
        for col in (2, 3, 4, 5, 6):
            ws.cell(row=i, column=col).number_format = YEN_FORMAT
        ws.cell(row=i, column=7).number_format = PCT_FORMAT
    for col, width in zip("ABCDEFG", [12, 12, 12, 12, 12, 12, 10]):
        ws.column_dimensions[col].width = width


def write_categories(wb, months):
    ws = ensure_sheet(wb, "カテゴリ別", CATEGORY_HEADERS)
    E = f"明細!$E$2:$E${MAX_ROW}"
    C = f"明細!$C$2:$C${MAX_ROW}"
    D = f"明細!$D$2:$D${MAX_ROW}"
    G = f"明細!$G$2:$G${MAX_ROW}"
    for i, ym in enumerate(months, start=2):
        ws.cell(row=i, column=1, value=ym)
        for j, cat in enumerate(EXPENSE_CATEGORIES, start=2):
            col = get_column_letter(j)
            ws.cell(row=i, column=j, value=f'=SUMIFS({E},{G},$A{i},{C},"支出",{D},{col}$1)')
            ws.cell(row=i, column=j).number_format = YEN_FORMAT
        last_cat = get_column_letter(len(EXPENSE_CATEGORIES) + 1)
        ws.cell(row=i, column=len(CATEGORY_HEADERS), value=f"=SUM(B{i}:{last_cat}{i})")
        ws.cell(row=i, column=len(CATEGORY_HEADERS)).number_format = YEN_FORMAT
    ws.column_dimensions["A"].width = 12
    for j in range(2, len(CATEGORY_HEADERS) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 12


def main():
    p = argparse.ArgumentParser(description="お小遣いアプリのCSVをExcelブックへ反映する")
    p.add_argument("entries_csv", help="「お小遣い_明細.csv」")
    p.add_argument("budgets_csv", help="「お小遣い_予算.csv」")
    p.add_argument("--xlsx", default=DEFAULT_XLSX, help="出力先のExcelファイル")
    args = p.parse_args()

    entries = parse_entries(read_csv(args.entries_csv))
    budgets = parse_budgets(read_csv(args.budgets_csv))

    if os.path.exists(args.xlsx):
        wb = load_workbook(args.xlsx)
    else:
        wb = Workbook()
        wb.remove(wb.active)

    write_entries(wb, entries)
    write_budgets(wb, budgets)
    months = months_in_use(entries, budgets)
    write_monthly(wb, months)
    write_categories(wb, months)

    # 先頭に「月次集計」を見せる（明細より前に並べる）
    order = ["月次集計", "カテゴリ別", "明細", "予算"]
    rest = [s for s in wb.sheetnames if s not in order]
    wb._sheets = [wb[s] for s in order + rest]
    wb.active = 0

    wb.save(args.xlsx)
    print(f"明細 {len(entries)} 件 / 予算 {len(budgets)} 件 を反映しました: {args.xlsx}")


if __name__ == "__main__":
    sys.exit(main())
