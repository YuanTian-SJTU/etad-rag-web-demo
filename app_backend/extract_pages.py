import json
import os
from pathlib import Path
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]
PDF_DIR = ROOT / "data" / "pdfs"
OUT_DIR = ROOT / "data" / "text_cache"
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_FILE = OUT_DIR / "pages.jsonl"

def guess_doc_type(filename: str) -> str:
    fn = filename.lower()
    if fn.startswith("di-mpc-ipfdpm"):
        return "L1_DAD"
    if fn.startswith("di-mpc-setap"):
        return "ITC_Update"
    if fn.startswith("etad-dlr-dd-0008"):
        return "ETAD_ATBD"
    if fn.startswith("etad-dlr-ps-0002"):
        return "ETAD_PDD"
    if fn.startswith("etad-dlr-ps-0014"):
        return "ETAD_PFS"
    return "UNKNOWN"

def extract_pdf(pdf_path: Path):
    reader = PdfReader(str(pdf_path))
    n = len(reader.pages)
    for i in range(n):
        try:
            text = reader.pages[i].extract_text() or ""
        except Exception as e:
            text = ""
        rec = {
            "doc": guess_doc_type(pdf_path.name),
            "filename": pdf_path.name,
            "page": i + 1,   # human-readable page number
            "text": text.replace("\u0000", "").strip()
        }
        yield rec

def main():
    pdfs = sorted(PDF_DIR.glob("*.pdf"))
    if not pdfs:
        raise SystemExit(f"No PDFs found in {PDF_DIR}")

    count_pages = 0
    count_nonempty = 0

    with OUT_FILE.open("w", encoding="utf-8") as f:
        for pdf in pdfs:
            for rec in extract_pdf(pdf):
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
                count_pages += 1
                if rec["text"]:
                    count_nonempty += 1

    print(f"Wrote {OUT_FILE}")
    print(f"Total pages: {count_pages}, non-empty pages: {count_nonempty}")

if __name__ == "__main__":
    main()
