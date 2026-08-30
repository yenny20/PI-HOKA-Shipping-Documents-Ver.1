"""
Style Master: a small, user-editable lookup table keyed by Style No. that
supplies the two pieces of information that can NOT be derived reliably
from the Fabric BOM file (English fiber-content wording, Vietnamese
product name/brand/purpose). See README for why.

Stored as a simple CSV so the user can:
  - start from nothing (blank table),
  - import/replace it with a file they already maintain,
  - edit entries in the web UI,
  - download the updated table to keep for next time.

This module has NO opinion about where the CSV file lives -- the app
decides (uploaded file, seed file shipped in the repo, or blank).
"""
from dataclasses import dataclass, asdict
import csv
import io

FIELDS = ["style_no", "content_en", "vn_name", "vn_brand", "vn_purpose"]


@dataclass
class StyleInfo:
    style_no: str
    content_en: str = ""
    vn_name: str = ""
    vn_brand: str = "HOKA"
    vn_purpose: str = "Hàng mẫu"


def load_csv_bytes(data: bytes) -> dict:
    text = data.decode("utf-8-sig")
    reader = csv.DictReader(io.StringIO(text))
    out = {}
    for row in reader:
        style_no = str(row.get("style_no", "")).strip()
        if not style_no:
            continue
        out[style_no] = StyleInfo(
            style_no=style_no,
            content_en=row.get("content_en", "") or "",
            vn_name=row.get("vn_name", "") or "",
            vn_brand=row.get("vn_brand", "") or "HOKA",
            vn_purpose=row.get("vn_purpose", "") or "Hàng mẫu",
        )
    return out


def load_csv_path(path: str) -> dict:
    with open(path, "rb") as f:
        return load_csv_bytes(f.read())


def to_csv_bytes(styles: dict) -> bytes:
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=FIELDS)
    writer.writeheader()
    for style_no in sorted(styles.keys()):
        writer.writerow(asdict(styles[style_no]))
    return buf.getvalue().encode("utf-8-sig")


def get(styles: dict, style_no: str) -> StyleInfo:
    style_no = str(style_no).strip()
    return styles.get(style_no) or StyleInfo(style_no=style_no)


def upsert(styles: dict, info: StyleInfo):
    styles[str(info.style_no).strip()] = info
