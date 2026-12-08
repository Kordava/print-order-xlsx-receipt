"""Verify print-order-xlsx-receipt through its installed CLI."""
import json
import subprocess
import tempfile
import unittest
from pathlib import Path
import select
from urllib.request import urlopen
from xml.etree import ElementTree as ET
from zipfile import ZipFile


def command(*args, expected=0, input=None, cwd=None):
    """Run the installed command and require the expected exit status."""
    result = subprocess.run(["print-order-xlsx-receipt", *args], input=input, text=True, cwd=cwd,
                            capture_output=True, timeout=12)
    if result.returncode != expected:
        raise AssertionError(f"status {result.returncode}: {result.stderr}")
    return result


class CommandTests(unittest.TestCase):
    """Exercise the external command and its resulting state."""


    def test_receipt_keeps_sparse_rows_and_addresses(self):
        """Open real XLSX and HTTP receipts before and after the simulated worker runs."""
        fixture = Path(__file__).resolve().parents[1] / "examples/orders.xlsx"
        ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
        with tempfile.TemporaryDirectory() as work:
            output = Path(work) / "receipt.xlsx"
            with subprocess.Popen(["print-order-xlsx-receipt", fixture, output, "--port", "0"],
                                  stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True) as server:
                try:
                    ready, _, _ = select.select([server.stdout], [], [], 5)
                    self.assertTrue(ready)
                    address = server.stdout.readline().strip()
                    self.assertTrue(address.startswith("http://127.0.0.1:"), address)
                    with ZipFile(output) as book:
                        sheet = ET.fromstring(book.read("xl/worksheets/sheet1.xml"))
                        relationships = ET.fromstring(book.read("xl/worksheets/_rels/sheet1.xml.rels"))
                    cells = {cell.get("r"): "".join(cell.itertext()) for cell in sheet.iter(ns + "c")}
                    self.assertEqual(cells, {"A1": "Order", "B1": "Receipt", "A2": "Atlas", "A4": "Map",
                                             "B2": address + "/receipt/2", "B4": address + "/receipt/4"})
                    relation_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                    targets = {link.get("Id"): link.get("Target") for link in relationships}
                    self.assertEqual({link.get("ref"): targets[link.get(relation_id)]
                                      for link in sheet.iter(ns + "hyperlink")},
                                     {"B2": cells["B2"], "B4": cells["B4"]})
                    for ref, title in (("B2", "Atlas"), ("B4", "Map")):
                        with urlopen(cells[ref], timeout=3) as reply:
                            self.assertEqual(reply.status, 202)
                            self.assertEqual(json.load(reply), {"order": title, "status": "pending"})
                    with urlopen(address + "/process", data=b"", timeout=3) as reply:
                        self.assertEqual(json.load(reply), {"processed": 2})
                    for ref, title in (("B2", "Atlas"), ("B4", "Map")):
                        with urlopen(cells[ref], timeout=3) as reply:
                            self.assertEqual(reply.headers.get_content_type(), "application/pdf")
                            page = reply.read()
                            self.assertTrue(page.startswith(b"%PDF-1.4"))
                            self.assertIn(f"(Print order: {title})".encode(), page)
                finally:
                    server.terminate()
                    server.wait(timeout=4)


if __name__ == "__main__":
    unittest.main()
