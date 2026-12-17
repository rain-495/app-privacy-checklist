# -*- coding: utf-8 -*-
from pathlib import Path
from openpyxl import load_workbook

base = Path(__file__).resolve().parent.parent
p = base / "APP隐私合规检查表.xlsx"
wb = load_workbook(p)
print("sheets:", wb.sheetnames)
ws = wb["检查表"]
print("dims:", ws.max_row, ws.max_column)
print("title:", ws["A1"].value)
print("header:", [ws.cell(row=3, column=c).value for c in range(1, 10)])
print("first:", ws.cell(row=4, column=1).value, "|", ws.cell(row=4, column=3).value, "|", ws.cell(row=4, column=8).value)
print("last:", ws.cell(row=ws.max_row, column=1).value, "|", ws.cell(row=ws.max_row, column=3).value)
print("freeze:", ws.freeze_panes, "filter:", ws.auto_filter.ref)
print("dv:", [(str(dv.sqref), dv.formula1) for dv in ws.data_validations.dataValidation])
print("cond fmt ranges:", list(ws.conditional_formatting))
ws3 = wb["官方文件清单"]
print("doc rows:", ws3.max_row)
c = ws3.cell(row=3, column=6)
print("doc1:", ws3.cell(row=3, column=3).value, "|", c.value, "|", c.hyperlink.target if c.hyperlink else None)
ws4 = wb["统计"]
print("stat row5:", ws4["A5"].value, ws4["B5"].value, ws4["C5"].value, ws4["F5"].value)
print("md exists:", (base / "07_APP隐私合规检查表.md").exists())
md = (base / "07_APP隐私合规检查表.md").read_text(encoding="utf-8")
print("md lines:", len(md.splitlines()), "md chars:", len(md))
print("md head:", md.splitlines()[0])
