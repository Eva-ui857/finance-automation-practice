import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os

df_bank = pd.read_excel("data/银行流水.xlsx")
df_book = pd.read_excel("data/企业日记账.xlsx")

# 统一日期格式
df_bank["交易日期"] = pd.to_datetime(df_bank["交易时间"]).dt.date
df_book["交易日期"] = pd.to_datetime(df_book["日期"]).dt.date

# 拆分：银行收款、银行付款
bank_in = df_bank[["交易日期", "收款金额"]].copy()
bank_in = bank_in.rename(columns={"收款金额": "发生额"})

bank_out = df_bank[["交易日期", "付款金额"]].copy()
bank_out = bank_out.rename(columns={"付款金额": "发生额"})

book_credit = df_book[["交易日期", "贷方金额"]].copy()
book_credit = book_credit.rename(columns={"贷方金额": "发生额"})

book_debit = df_book[["交易日期", "借方金额"]].copy()
book_debit = book_debit.rename(columns={"借方金额": "发生额"})

df_in_merge = pd.merge(
    bank_in, book_credit,
    on=["交易日期", "发生额"],
    how="outer",
    indicator="对账标记")

df_out_merge = pd.merge(
    bank_out, book_debit,
    on=["交易日期", "发生额"],
    how="outer",
    indicator="对账标记")

df_merge_all = pd.concat([df_in_merge, df_out_merge], ignore_index=True)

df_merge_all["对账标记"] = df_merge_all["对账标记"].map({
    "both": "√匹配成功",
    "left_only": "×银行流水存在，账面无记录",
    "right_only": "×账面存在，银行流水无记录"})

if not os.path.exists("输出结果"):
    os.mkdir("输出结果")

df_merge_all.to_excel("输出结果/对账结果_原始表.xlsx", index=False)

# openpyxl 差异标红
wb = load_workbook("输出结果/对账结果_原始表.xlsx")
ws = wb.active
red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")

status_col = df_merge_all.columns.get_loc("对账标记") + 1

for row in range(2, ws.max_row + 1):
    cell_val = ws.cell(row=row, column=status_col).value
    if "×" in str(cell_val):
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col)
            cell = ws.cell(row=row, column=col)
            cell.fill = red_fill

wb.save("输出结果/对账结果_带差异标记.xlsx")
print("√对账完成！")
print(df_merge_all["对账标记"].value_counts())