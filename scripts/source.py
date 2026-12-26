"""Return a bounded plain-text excerpt from a local brief."""
import argparse
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

parser = argparse.ArgumentParser()
parser.add_argument("file", type=Path)
parser.add_argument("--start", type=int, default=0)
parser.add_argument("--limit", type=int, default=12000)
args = parser.parse_args()
path = args.file
if path.suffix.lower() == ".docx":
    with ZipFile(path) as doc:
        root = ET.fromstring(doc.read("word/document.xml"))
    lines = ["".join(t.text or "" for t in p.iterfind(".//{*}t"))
             for p in root.iterfind(".//{*}p")]
    text = "\n".join(line for line in lines if line.strip())
elif path.suffix.lower() == ".pdf":
    import pymupdf
    with pymupdf.open(path) as doc:
        text = "\n".join(page.get_text() for page in doc)
else:
    text = path.read_text(encoding="utf-8-sig")
end = min(args.start + args.limit, len(text))
print(text[args.start:end])
print(f"\n[{args.start}:{end} of {len(text)} chars]")

