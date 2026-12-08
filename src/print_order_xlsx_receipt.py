"""Return a print workbook with stable receipt links and a local PDF queue."""
import argparse
import json
import re
import sys
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import urlsplit


from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def read_part(archive, name):
    """Parse an expected small XLSX XML part."""
    if archive.getinfo(name).file_size > 1_000_000:
        raise ValueError(f"workbook part is too large: {name}")
    return ET.fromstring(archive.read(name))


def shared_strings(archive):
    """Read the optional workbook shared-string table."""
    name = "xl/sharedStrings.xml"
    if name not in archive.namelist():
        return []
    return ["".join(node.itertext()) for node in read_part(archive, name).findall(NS + "si")]


def cell_text(cell, strings):
    """Read an inline, shared, or scalar spreadsheet cell."""
    if cell.get("t") == "inlineStr":
        return "".join(cell.find(NS + "is").itertext())
    value = cell.findtext(NS + "v", "")
    return strings[int(value)] if cell.get("t") == "s" else value


PART = "xl/worksheets/sheet1.xml"
LINK_PART = "xl/worksheets/_rels/sheet1.xml.rels"
RELATIONSHIP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006/relationships"


def add_text(row, ref, value):
    """Add an inline text cell to a worksheet row."""
    cell = ET.SubElement(row, NS + "c", r=ref, t="inlineStr")
    ET.SubElement(ET.SubElement(cell, NS + "is"), NS + "t").text = value


def receipt(source, output, address):
    """Add a receipt in column B of each populated order row."""
    with ZipFile(source) as incoming:
        strings = shared_strings(incoming)
        sheet = read_part(incoming, PART)
        rows = sheet.findall(f"{NS}sheetData/{NS}row")
        if not rows or rows[0].get("r") != "1":
            raise ValueError("the first row must be the order header")
        if sheet.find(NS + "hyperlinks") is not None or LINK_PART in incoming.namelist():
            raise ValueError("workbook must have no existing sheet links")
        links = ET.Element(NS + "hyperlinks")
        relationships = ET.Element("Relationships", xmlns=PACKAGE)
        jobs = {}
        for row in rows:
            number = row.get("r", "")
            if not number.isascii() or not number.isdecimal():
                raise ValueError("invalid row coordinates")
            cells = {cell.get("r"): cell for cell in row}
            if "B" + number in cells:
                raise ValueError("receipt requires an empty column B")
            order_cell = cells.get("A" + number)
            order = cell_text(order_cell, strings).strip() if order_cell is not None else ""
            if number == "1":
                if order != "Order":
                    raise ValueError("column A must be titled Order")
                add_text(row, "B1", "Receipt")
            elif order:
                if number in jobs or not re.fullmatch(r"[a-zA-Z0-9 -]{1,60}", order):
                    raise ValueError(f"invalid order at row {number}")
                jobs[number] = order
                ref, url = "B" + number, f"{address}/receipt/{number}"
                relation = "printReceipt" + number
                add_text(row, ref, url)
                ET.SubElement(links, NS + "hyperlink", {"ref": ref, f"{{{RELATIONSHIP}}}id": relation})
                ET.SubElement(relationships, "Relationship", Id=relation, Type=RELATIONSHIP + "/hyperlink",
                              Target=url, TargetMode="External")
        if jobs:
            later_tags = {"printOptions", "pageMargins", "pageSetup", "headerFooter",
                          "rowBreaks", "colBreaks", "drawing", "extLst"}
            position = next((index for index, child in enumerate(sheet)
                             if child.tag.removeprefix(NS) in later_tags), len(sheet))
            sheet.insert(position, links)
        with ZipFile(output, "x") as outgoing:
            for info in incoming.infolist():
                body = ET.tostring(sheet, encoding="utf-8") if info.filename == PART else incoming.read(info)
                outgoing.writestr(info, body)
            if jobs:
                outgoing.writestr(LINK_PART, ET.tostring(relationships, encoding="utf-8"))
    return jobs


def pdf(text):
    """Build a single-page PDF for a validated ASCII order title."""
    line = f"BT /F1 22 Tf 72 725 Td (Print order: {text}) Tj ET".encode()
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        f"<< /Length {len(line)} >>\nstream\n".encode() + line + b"\nendstream",
    ]
    doc, offsets = b"%PDF-1.4\n", []
    for number, body in enumerate(objects, 1):
        offsets.append(len(doc))
        doc += f"{number} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(doc)
    doc += b"xref\n0 6\n0000000000 65535 f \n"
    for offset in offsets:
        doc += f"{offset:010d} 00000 n \n".encode()
    return doc + f"trailer << /Size 6 /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()


class ReceiptHandler(BaseHTTPRequestHandler):
    """Serve the print queue's local status and completed documents."""

    def respond(self, code, body, mime="application/json"):
        """Send a typed response to a receipt request."""
        self.send_response(code)
        self.send_header("Content-Type", mime)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        """Read a receipt without changing its job."""
        path = urlsplit(self.path).path
        row = path.removeprefix("/receipt/")
        if not path.startswith("/receipt/") or row not in self.server.jobs:
            self.respond(404, b'{"error":"unknown receipt"}')
        elif row in self.server.finished:
            self.respond(200, self.server.finished[row], "application/pdf")
        else:
            body = json.dumps({"order": self.server.jobs[row], "status": "pending"}).encode()
            self.respond(202, body)

    def do_POST(self):
        """Process the local queue once on the demonstrator's explicit signal."""
        if self.path != "/process":
            self.respond(404, b'{"error":"unknown operation"}')
            return
        if not self.server.finished:
            self.server.finished = {row: pdf(order) for row, order in self.server.jobs.items()}
        self.respond(200, json.dumps({"processed": len(self.server.finished)}).encode())


def main():
    """Publish a receipt workbook and serve its linked print jobs."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source")
    parser.add_argument("receipt")
    parser.add_argument("--port", type=int, default=8080)
    args = parser.parse_args()
    try:
        with HTTPServer(("127.0.0.1", args.port), ReceiptHandler) as server:
            address = f"http://127.0.0.1:{server.server_port}"
            server.jobs = receipt(args.source, args.receipt, address)
            server.finished = {}
            print(address, flush=True)
            server.serve_forever()
    except KeyboardInterrupt:
        return 0
    except (OSError, KeyError, ValueError, BadZipFile, ET.ParseError) as error:
        print(error, file=sys.stderr)
        return 2
