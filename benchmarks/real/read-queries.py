"""Use a second reader to check exported Power Query packages without refreshing."""
from pathlib import Path
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from pyopenvba.powerquery import PowerQueryWorkbook


def inspect(path):
    book = PowerQueryWorkbook(path)
    with ZipFile(path) as parts:
        connections = ET.fromstring(parts.read("xl/connections.xml"))
        tables = [name for name in parts.namelist()
                  if name.startswith("xl/queryTables/queryTable") and name.endswith(".xml")]
        queries = book.queries()
        assert len(queries) == len(connections) > 0
        assert sum(q.load_enabled for q in queries) == len(tables)
        for item in connections:
            properties = item.find("{*}dbPr")
            assert properties is not None
            assert properties.get("connection", "").startswith(
                "Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=")
            assert item.get("savePassword") == "0" and item.get("refreshOnLoad") == "0"
        for name in tables:
            assert ET.fromstring(parts.read(name)).get("refreshOnLoad") == "0"
        for q in queries:
            assert bool(q.target_name) == q.load_enabled
            assert q.load_target == ("table" if q.load_enabled else "connection-only")
            assert q.query_id and not q.loads_to_data_model and not q.is_private
            assert not q.refresh.on_open and not q.refresh.background
            assert q.formula.lstrip().startswith("let")
    return len(queries), len(tables)


if __name__ == "__main__":
    files = [Path(s) for s in sys.argv[1:]]
    if not files:
        raise SystemExit("Provide one or more Power Query workbooks.")
    checks = [inspect(path) for path in files]
    print(f"Read {len(checks)} workbooks, {sum(a for a, _ in checks)} queries "
          f"and {sum(b for _, b in checks)} result tables.")
