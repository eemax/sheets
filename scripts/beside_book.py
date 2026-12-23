"""Writes internal/cli/testdata/excel-edits/books/beside.xlsx: tables with cells
beside them, one filtered, one with rows folded, and five under a rule that reads
cells by address. With "rules", books/rules.xlsx: tables under several rules, over
the table, beside it and over both; with "within", books/within.xlsx: under rules
inside the table that read other rows.

  uv run --with openpyxl python scripts/beside_book.py <out.xlsx> [rules|within]
"""
import datetime
import sys
from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn
from openpyxl.worksheet.filters import FilterColumn, Filters, AutoFilter
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule, Rule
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
fill=lambda c: PatternFill(bgColor=c,fill_type="solid")
def beside():
    ws,t=sheet("Filtered","Fruit")
    t.autoFilter=AutoFilter(ref="A1:C7",filterColumn=[FilterColumn(colId=1,filters=Filters(filter=["3","2","4","6"]))])
    for r in (3,5): ws.row_dimensions[r].hidden=True
    ws,t=sheet("Folded","Folds")
    for r in (4,5): ws.row_dimensions[r].outlineLevel=1; ws.row_dimensions[r].hidden=True
    ws.row_dimensions[6].collapsed=True
    for name,ref,f in [("Own","A2:E10","$B2>2"),("Each","A2:E10","B2>2"),("Other","A2:E10","$E2>40"),("Fixed","A2:E10","$B$5>2"),("Above","A2:E10","$B1>2")]:
        ws,t=sheet(name,"T"+name)
        ws.conditional_formatting.add(ref,FormulaRule(formula=[f],fill=fill("FFC7CE")))
        dv=DataValidation(type="custom",formula1=f,allow_blank=True); dv.add(ref); ws.add_data_validation(dv)
def rules():
    red,blue,green=(dict(fill=fill(c)) for c in ("FFC7CE","BDD7EE","C6EFCE"))
    says=lambda f,look=red,**k: FormulaRule(formula=[f],**look,**k)
    top=lambda: Rule(type="top10",rank=2,dxf=says("1").dxf)
    twice=lambda: Rule(type="duplicateValues",dxf=says("1",blue).dxf)
    # What stands on each sheet, in the order of its rules.
    for name,of in [
        ("Order",[("A2:E10",says("$B2>2",stopIfTrue=True)),("B2:B7",CellIsRule(operator="greaterThan",formula=["3"],**green)),("A2:E10",says("$E2>40",blue)),("E2:E10",CellIsRule(operator="greaterThan",formula=["50"],**green))]),
        ("Mix",[("A2:E10",twice()),("A2:E10",says("$B2>2")),("A2:E10",top())]),
        ("Wide",[("A2:E10",top()),("A2:E10",ColorScaleRule(start_type="min",start_color="FFFFFF",end_type="max",end_color="63BE7B")),("A2:E10",DataBarRule(start_type="min",end_type="max",color="638EC6")),("A2:E10",IconSetRule("3Arrows","percent",[0,33,67]))]),
        ("Multi",[("A2:A10 E2:E10",says("$B2>2"))]),
        ("Side",[("E2:E10",says("$B2>2"))]),
        ("Inside",[("A2:C10",says("$E2>40"))]),
        ("Apart",[("G2:G10",says("$B2>$E2"))]),
        ("Refs",[("A2:E10",says("B2>$H$1")),("A2:E10",says("SUM($B$2:$B2)>9",blue)),("A2:E10",says("COUNTIF($A:$A,$A2)>1",green)),("A2:E10",says("ROW()>3"))]),
        ("Lost",[("A2:E10",says("IFERROR($B$4,99)>4")),("A2:E10",says("IFERROR($B3,99)>4",blue)),("A2:E10",says("$B$4>1",green))]),
    ]:
        ws,t=sheet(name,"R"+name)
        for ref,r in of: ws.conditional_formatting.add(ref,r)
        for ref,r in of:
            if r.type=="expression":
                dv=DataValidation(type="custom",formula1=r.formula[0],allow_blank=True); [dv.add(x) for x in ref.split()]; ws.add_data_validation(dv)
                break
def within():
    # Rules inside the table alone, that read the row above and further.
    for name in ("Cells","Gone","Rows","Out"):
        ws,t=sheet(name,"W"+name)
        ws.conditional_formatting.add("A2:C7",FormulaRule(formula=["$A2<>$A1"],fill=fill("FFC7CE")))
        ws.conditional_formatting.add("C4:C7",FormulaRule(formula=["$B2>2"],fill=fill("BDD7EE")))
        ws.conditional_formatting.add("B2:B7",FormulaRule(formula=["$B3>2"],fill=fill("C6EFCE")))
        dv=DataValidation(type="custom",formula1="$A2<>$A1",allow_blank=True); dv.add("A2:C7"); ws.add_data_validation(dv)
{"rules":rules,"within":within}.get("".join(sys.argv[2:]),beside)()
wb.properties.creator="sheets"; wb.properties.created=wb.properties.modified=datetime.datetime(2026,12,23)
wb.save(sys.argv[1])
