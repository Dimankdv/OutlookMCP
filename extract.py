"""Local, bounded text extraction. Never invoke Office or external converters."""
import sys
import re
from zipfile import ZipFile
from xml.etree import ElementTree as ET

def parts(path, ext):
    if ext == ".pdf":
        from pypdf import PdfReader
        pdf = PdfReader(path)
        for page in pdf.pages:
            yield page.extract_text() or ""
        return
    with ZipFile(path) as z:
        if len(z.infolist()) > 5000 or sum(i.file_size for i in z.infolist()) > 64*1024**2:
            raise ValueError("archive limits")
        def xml(name):
            raw = z.read(name)
            if b"<!DOCTYPE" in raw or b"\x00" in raw:
                raise ValueError("unsupported XML")
            return ET.fromstring(raw)
        def runs(node):
            return "".join(t.text or "" for t in node.iterfind(".//{*}t"))
        if ext == ".docx":
            for p in xml("word/document.xml").iterfind(".//{*}p"):
                yield runs(p)
            return
        names = sorted(z.namelist(), key=lambda n: (len(n), n))
        if ext == ".pptx":
            for n in names:
                if re.fullmatch(r"ppt/slides/slide[0-9]+\.xml", n):
                    yield "[" + n + "]"
                    for p in xml(n).iterfind(".//{*}p"):
                        yield runs(p)
            return
        strings = []
        if "xl/sharedStrings.xml" in names:
            strings = [runs(s) for s in xml("xl/sharedStrings.xml")]
        for n in names:
            if not re.fullmatch(r"xl/worksheets/sheet[0-9]+\.xml", n):
                continue
            yield "[" + n + "]"
            for row in xml(n).iterfind(".//{*}row"):
                for cell in row.iterfind("{*}c"):
                    val = cell.findtext("{*}v", "")
                    kind = cell.get("t")
                    if kind == "s":
                        val = strings[int(val)]
                    elif kind == "inlineStr":
                        val = runs(cell)
                    elif not val and cell.find("{*}f") is not None:
                        val = "=" + cell.findtext("{*}f", "")
                    yield cell.get("r", "") + " " + val

if __name__ == "__main__":
    total = 0
    for part in parts(sys.argv[1], sys.argv[2]):
        total += len(part) + 1
        if total > 4_000_000:
            raise ValueError("text too large")
        sys.stdout.buffer.write((part + "\n").encode("utf-8"))

