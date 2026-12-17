# SPDX-License-Identifier: AGPL-3.0-only
"""Prepare new, macro-free Excel inputs for capture-editing.ps1 (requires openpyxl)."""
import json
from pathlib import Path
from zipfile import ZipFile

import openpyxl

p = Path(__file__).resolve().parents[1] / "target/excel-fixtures"
p.mkdir(parents=True, exist_ok=True)
openpyxl.Workbook().save(p / "empty.xlsx")
for version in (1, 2):
    ext = ('<extLst><ext uri="{D14903EA-33C4-47F7-8F05-3474C54BE107}">'
           '<w:version xmlns:w="http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion" '
           f'setVersion="{version}"/></ext></extLst></workbook>')
    with ZipFile(p / "empty.xlsx") as src, ZipFile(p / f"v{version}.xlsx", "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/workbook.xml":
                data = data.replace(b"</workbook>", ext.encode())
            dst.writestr(name, data)

cases = {
    "dynamic-reference": ["B2#", "B2#*2", "SORT(B2#,1,-1)", "OFFSET(B2,0,0,A1,1)", "INDEX(B2#,0,1)"],
    "dynamic-reopen": ["B2#", "B2#*2", "SORT(B2#,1,-1)"],
    "text-boundary": [
        f'LEN(TEXT{fn}("abXcdXef","{sep}",{idx},{m},{e}))'
        for fn in ("BEFORE", "AFTER")
        for sep, idx, m, e in [('X', 1, 0, 0), ('x', -1, 1, 0), ('x', 1, 0, 0),
                                ('z', 1, 0, 1), ('X', 3, 0, 1), ('X', 0, 0, 0)]],
    "compatibility-slice": ['MID("😀abc",3,1)', 'MID("A😀BCD",2,2)',
                            'REPLACE("😀abc",3,1,"X")', 'REPLACE("A😀BCD",2,2,"x")'],
    "compatibility-search": ['FIND("b","😀abc")', 'SEARCH("B","😀abc")',
                             'FIND("z","😀abc")', 'SEARCH("a","😀abc",3)'],
    "compatibility-toggle": ['LEN("😀")', 'SEQUENCE(LEN("😀"))', 'MID("😀abc",3,1)', 'REPLACE("😀abc",3,1,"X")'],
    "day-count-options": ['DAYS(C1,B1)', 'DAYS360(B1,C1,FALSE)', 'DAYS360(B1,C1,TRUE)']
                         + [f'ROUND(YEARFRAC(B1,C1,{i})*360,0)' for i in range(6)],
    "week-return-types": [f'{fn}(B1,{n})' for fn in ['WEEKDAY', 'WEEKNUM']
                          for n in [1, 2, 3, 11, 12, 13, 14, 15, 16, 17, 21, 99]],
    "unique-options": [f'UNIQUE(A1:C3,{i},{j})' for i in range(2) for j in range(2)],
    "match-options": ['MATCH(3,{1,3,5},0)', 'MATCH(4,{1,3,5},1)', 'MATCH(4,{5,3,1},-1)',
                      'MATCH(4,{1,3,5},0)', 'MATCH("a*",{"bc","ab"},0)', 'XMATCH(2,{2,3,2},0,-1)'],
    "map-shapes": ['MAP({1;2},{10,20},LAMBDA(x,y,x+y))', 'MAP({1,2;3,4},J10,LAMBDA(x,y,x+y))',
                   'MAP({1,2},{3,4},LAMBDA(x,y,x+y))'],
    "lambda-arity": ['LAMBDA(x,y,x+y)(1,2)', 'LAMBDA(x,y,x+y)(1,)', 'LAMBDA(x,y,x+y)(1)', 'LAMBDA(x,x)(1,2)'],
    "isomitted": ['LAMBDA(x,y,--ISOMITTED(y))(1,)', 'LAMBDA(x,--ISOMITTED(x))(0)',
                  'LAMBDA(x,--ISOMITTED(x))(A2)', 'LAMBDA(x,LAMBDA(x,--ISOMITTED(x))(1))(A2)'],
}
(p / 'cases.json').write_text(json.dumps(cases), encoding="ascii")
