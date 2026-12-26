# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
"""Single-request XMLA fixture backed by a private Excel Data Model in Parallels.
Run only in a scratch directory containing the Japanese cube321.xlsx probe.
No network-provided statement or file path is passed to Excel.
"""
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from xml.sax.saxutils import escape
import json
import os
import subprocess
import threading
import time
import uuid
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
BOOK = Path("cube321.xlsx").resolve(strict=True)
ROWS = ["[IbisRows].[Region]." + x for x in ("&[East]", "&[West]", "[All]")]
MDX = "WITH MEMBER [Measures].[DoubleAmount] AS 2 * [Measures].[合計 / Amount] SELECT {[Measures].[DoubleAmount]} ON COLUMNS, {[IbisRows].[Region].&[East],[IbisRows].[Region].&[West],[IbisRows].[Region].[All]} ON ROWS FROM [Model]"
PS = "$ErrorActionPreference='Stop'; $x=New-Object -ComObject Excel.Application; if($x.Visible -or $x.Workbooks.Count){throw 'Expected private Excel'}; $b=$null; try {$x.DisplayAlerts=$false; $x.AutomationSecurity=3; $b=$x.Workbooks.Open(($env:D+'cube321.xlsx'),0,$true);$b.Model.Initialize(); $db=$b.Model.DataModelConnection.ModelConnection.ADOConnection; $rs=$db.Execute('WITH MEMBER [Measures].[DoubleAmount] AS 2 * '+$b.Worksheets.Item(1).PivotTables('CubeTest').CubeFields.Item(5).Name+' SELECT {[Measures].[DoubleAmount]} ON COLUMNS, {[IbisRows].[Region].&[East],[IbisRows].[Region].&[West],[IbisRows].[Region].[All]} ON ROWS FROM [Model]'); while(!$rs.EOF){$rs.Fields.Item(0).Value; $rs.Fields.Item(1).Value;$rs.MoveNext()};$rs.Close()}finally{if($b){$b.Close($false)};if(!$x.Workbooks.Count){$x.Quit()}}; 'DONE'"
CONFIG = dict(sheet="Source", pivot="CubeTest", catalog="Model", statement=MDX,
              axes=[[["[Measures].[DoubleAmount]"]], [[r] for r in ROWS]],
              row_labels=["East", "West", "総計"], column_labels=["合計 / Amount"])


def calculate():
    log = BOOK.with_name(uuid.uuid4().hex + ".log")
    command = log.with_suffix(".cmd")
    with command.open("x", encoding="ascii", newline="\r\n") as script:
        script.write('@echo off\nset "D=%~dp0"\npowershell.exe -NoProfile -NonInteractive -Command "')
        script.write(PS + '" > "%D%' + log.name + '" 2>&1\n')
    try:
        app = Path.home() / "Parallels/Windows 11.pvm/Windows 11.app"
        subprocess.run(["open", "-a", app, command], check=True)
        for _ in range(130):
            if log.exists():
                lines = log.read_text(encoding="cp932", errors="replace").splitlines()
                if lines and lines[-1] == "DONE":
                    if lines[:6] != ["East", "14", "West", "18", "", "32"]:
                        raise RuntimeError("Unexpected Excel result")
                    print("Windows Excel MDX", lines[:6])
                    log.unlink()
                    return lines[1:6:2]
            time.sleep(.1)
        raise TimeoutError(str(log))
    finally:
        command.unlink(missing_ok=True)


class Probe(BaseHTTPRequestHandler):
    def do_POST(self):
        size = int(self.headers["Content-Length"])
        if not 0 < size < 4096 or self.path != "/xmla":
            return self.send_error(400)
        root = ET.fromstring(self.rfile.read(size))
        if root.findtext(".//{*}Statement") != MDX or root.findtext(".//{*}Catalog") != "Model":
            return self.send_error(403)
        values = calculate()
        axes = ""
        for i, axis in enumerate(CONFIG["axes"]):
            tuples = "".join(f"<Tuple><Member><UName>{escape(name)}</UName></Member></Tuple>"
                             for (name,) in axis)
            axes += f'<Axis name="Axis{i}"><Tuples>{tuples}</Tuples></Axis>'
        cells = "".join(f'<Cell CellOrdinal="{i}"><Value>{n}</Value></Cell>'
                        for i, n in enumerate(values))
        response = ('<Envelope xmlns="http://schemas.xmlsoap.org/soap/envelope/"><Body>'
                    '<ExecuteResponse xmlns="urn:schemas-microsoft-com:xml-analysis"><return>'
                    '<root xmlns="urn:schemas-microsoft-com:xml-analysis:mddataset">'
                    f'<Axes>{axes}</Axes><CellData>{cells}</CellData>'
                    '</root></return></ExecuteResponse></Body></Envelope>').encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/xml")
        self.send_header("Content-Length", str(len(response)))
        self.end_headers()
        self.wfile.write(response)


if __name__ == "__main__":
    with HTTPServer(("127.0.0.1", 0), Probe) as server:
        env = {k: v for k, v in os.environ.items() if not k.startswith("IBIS_VBA_")}
        env.update(IBIS_VBA_QUERY_BOOK=str(BOOK), IBIS_VBA_XMLA_BINDING=json.dumps(CONFIG),
                   IBIS_VBA_WEB_URL=f"http://127.0.0.1:{server.server_port}/xmla")
        threading.Thread(target=server.handle_request, daemon=True).start()
        subprocess.run(["cargo", "test", "--locked", "-p", "ibis-office-xlsx", "--lib",
                        "excel_xmla_preview_and_apply", "--", "--ignored"], cwd=ROOT,
                       env=env, check=True)
