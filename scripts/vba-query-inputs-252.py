# SPDX-License-Identifier: AGPL-3.0-only
# Additional terms under AGPL-3.0 section 7(b): see NOTICE.
"""Generate private query inputs. Requires fastavro and pyarrow."""
import json
import sqlite3
import sys
from pathlib import Path

import fastavro
import pyarrow as pa
import pyarrow.parquet as pq

folder = Path(sys.argv[1])
folder.mkdir()
rows = [{"Team": team, "Amount": amount} for team, amount in
        [("North", 6), ("South", 9), ("North", 10)]]
(folder / "sales.json").write_text(json.dumps(rows))
(folder / "sales.jsonl").write_text("".join(json.dumps(row) + "\n" for row in rows))
(folder / "sales.tsv").write_text("Team\tAmount\n" + "".join(
    "{Team}\t{Amount}\n".format(**row) for row in rows))
with (folder / "sales.avro").open("xb") as f:
    fastavro.writer(f, {"type": "record", "name": "Sales", "fields": [
        {"name": "Team", "type": "string"}, {"name": "Amount", "type": "int"}
    ]}, rows)
table = pa.Table.from_pylist(rows)
pq.write_table(table, folder / "sales.parquet")
with pa.ipc.new_file(str(folder / "sales.arrow"), table.schema) as writer:
    writer.write_table(table)
with sqlite3.connect(folder / "sales.sqlite") as db:
    db.execute("CREATE TABLE Data(Team TEXT, Amount INTEGER)")
    db.executemany("INSERT INTO Data VALUES (:Team,:Amount)", rows)
