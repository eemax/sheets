"""Writes internal/cli/testdata/excel-edits/books/beside.xlsx: tables with cells
beside them, one filtered, one with rows folded, and five under a rule that reads
cells by address.

  uv run --with openpyxl python scripts/beside_book.py <out.xlsx>
"""
import datetime
import sys
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn
from openpyxl.worksheet.filters import FilterColumn, Filters, AutoFilter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
wb=Workbook(); wb.remove(wb.active)
rows=[("Apple",3,1.5),("Pear",1,2.5),("Plum",2,3.5),("Fig",5,4.5),("Lime",4,5.5),("Kiwi",6,6.5)]
def sheet(name,table):
    ws=wb.create_sheet(name)
    ws.append(["Item","Units","Price",None,"Beside"])
    for i,r in enumerate(rows): ws.append(list(r)+[None,(i+1)*10])
    t=Table(displayName=table,ref="A1:C7"); t.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True)
    t._initialise_columns(); 
    for c,h in zip(t.tableColumns,["Item","Units","Price"]): c.name=h
    ws.add_table(t)
    ws["E8"]=70; ws["E9"]=80
    ws["A10"]="below"; ws["B10"]=9; ws["E10"]=90
    ws["G1"]="=SUM(B2:B7)"; ws["G2"]="=SUM(E2:E10)"; ws["G3"]="=B5"; ws["G4"]="=E5"; ws["G5"]="=B10"
    return ws,t
ws,t=sheet("Filtered","Fruit")
t.autoFilter=AutoFilter(ref="A1:C7",filterColumn=[FilterColumn(colId=1,filters=Filters(filter=["3","2","4","6"]))])
for r in (3,5): ws.row_dimensions[r].hidden=True
ws,t=sheet("Folded","Folds")
for r in (4,5): ws.row_dimensions[r].outlineLevel=1; ws.row_dimensions[r].hidden=True
ws.row_dimensions[6].collapsed=True
fill=lambda c: PatternFill(bgColor=c,fill_type="solid")
for name,ref,f in [("Own","A2:E10","$B2>2"),("Each","A2:E10","B2>2"),("Other","A2:E10","$E2>40"),("Fixed","A2:E10","$B$5>2"),("Above","A2:E10","$B1>2")]:
    ws,t=sheet(name,"T"+name)
    ws.conditional_formatting.add(ref,FormulaRule(formula=[f],fill=fill("FFC7CE")))
    dv=DataValidation(type="custom",formula1=f,allow_blank=True); dv.add(ref); ws.add_data_validation(dv)
wb.properties.creator="sheets"; wb.properties.created=wb.properties.modified=datetime.datetime(2026,12,23)
wb.save(sys.argv[1])
