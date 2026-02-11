"""
Citation Library (Zotero-like) — Projects + Drag & Drop PDFs → Extract metadata → Rename/Store → Export Word Sources.xml

Fixes included:
- Uses pypdf (NOT PyPDF2)
- Fixes SQLite threading error by opening a thread-local DB connection inside the worker thread

Dependencies:
  pip install PySide6 pypdf requests

Run:
  python citation_library_app.py
"""

from __future__ import annotations

import os
import re
import sys
import json
import uuid
import time
import shutil
import hashlib
import sqlite3
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, List, Dict, Tuple

import xml.etree.ElementTree as ET

from PySide6.QtCore import Qt, QThread, Signal, QObject
from PySide6.QtGui import QAction
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QSplitter,
    QListWidget, QListWidgetItem, QTableWidget, QTableWidgetItem,
    QPushButton, QLabel, QFileDialog, QMessageBox, QLineEdit,
    QDialog, QDialogButtonBox, QCheckBox, QProgressBar, QMenu, QInputDialog,
    QFormLayout
)

# IMPORTANT: use pypdf
from pypdf import PdfReader

try:
    import requests
except Exception:
    requests = None


# =========================
# Word bibliography namespace
# =========================
BIB_NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
ET.register_namespace("b", BIB_NS)


def qn(tag: str) -> str:
    return f"{{{BIB_NS}}}{tag}"


# =========================
# Config
# =========================
APP_NAME = "CitationLibrary"
DEFAULT_LIBRARY_DIR = Path.home() / "CitationLibrary"


def get_config_path() -> Path:
    base = Path(os.getenv("APPDATA", str(Path.home())))
    cfg_dir = base / APP_NAME
    cfg_dir.mkdir(parents=True, exist_ok=True)
    return cfg_dir / "config.json"


def load_config() -> dict:
    p = get_config_path()
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"library_dir": str(DEFAULT_LIBRARY_DIR), "online_enrichment": True}


def save_config(cfg: dict) -> None:
    p = get_config_path()
    p.write_text(json.dumps(cfg, indent=2), encoding="utf-8")


# =========================
# Helpers
# =========================
DOI_RE = re.compile(r"(10\.\d{4,9}/[-._;()/:A-Z0-9]+)", re.IGNORECASE)


def norm_text(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^\w\s]", "", s)
    return s


def split_authors(authors: str) -> List[str]:
    if not authors:
        return []
    a = authors.strip()
    if ";" in a:
        return [p.strip() for p in a.split(";") if p.strip()]
    for sep in [" and ", "|"]:
        if sep in a.lower():
            return [p.strip() for p in re.split(sep, a, flags=re.IGNORECASE) if p.strip()]
    # If it's a long comma list, treat commas as separators
    if a.count(",") >= 3 and "doi.org" not in a.lower():
        parts = [p.strip() for p in a.split(",") if p.strip()]
        return parts
    return [a]


def author_last_first(author: str) -> Tuple[str, str]:
    author = author.strip()
    if "," in author:
        last, rest = author.split(",", 1)
        return last.strip(), rest.strip().replace(".", "")
    parts = author.split()
    last = parts[-1].strip() if parts else ""
    first = " ".join(parts[:-1]).strip().replace(".", "") if len(parts) > 1 else ""
    return last, first


def sanitize_filename(s: str, max_len: int = 140) -> str:
    s = (s or "").strip()
    if not s:
        return "untitled"
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r'[<>:"/\\|?*\x00-\x1F]', "", s)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip(" .")
    if len(s) > max_len:
        s = s[:max_len].rstrip()
    return s or "untitled"


def short_title(title: str, max_len: int = 90) -> str:
    t = re.sub(r"\s+", " ", (title or "").strip())
    t = re.sub(r"[^\w\s-]", "", t)
    t = t.strip().replace(" ", "-")
    if not t:
        return "untitled"
    if len(t) > max_len:
        t = t[:max_len].rstrip("-")
    return t


def compute_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def ensure_unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suf = path.suffix
    parent = path.parent
    i = 2
    while True:
        candidate = parent / f"{stem}_{i}{suf}"
        if not candidate.exists():
            return candidate
        i += 1


# =========================
# PDF metadata extraction
# =========================
@dataclass
class ExtractedMetadata:
    title: Optional[str] = None
    authors: Optional[str] = None
    year: Optional[str] = None
    journal: Optional[str] = None
    volume: Optional[str] = None
    issue: Optional[str] = None
    pages: Optional[str] = None
    doi: Optional[str] = None
    url: Optional[str] = None
    abstract: Optional[str] = None
    keywords: Optional[str] = None
    publisher: Optional[str] = None
    language: Optional[str] = None
    source_type: str = "JournalArticle"


def extract_pdf_text_first_pages(pdf_path: Path, max_pages: int = 2, max_chars: int = 20000) -> str:
    try:
        reader = PdfReader(str(pdf_path))
        parts = []
        for i in range(min(max_pages, len(reader.pages))):
            try:
                parts.append(reader.pages[i].extract_text() or "")
            except Exception:
                continue
        text = "\n".join(parts)
        return text[:max_chars]
    except Exception:
        return ""


def extract_pdf_docinfo(pdf_path: Path) -> Dict[str, str]:
    try:
        reader = PdfReader(str(pdf_path))
        info = reader.metadata or {}
        out = {}
        for k, v in info.items():
            if v is None:
                continue
            out[str(k)] = str(v)
        return out
    except Exception:
        return {}


def heuristic_extract_from_pdf(pdf_path: Path) -> ExtractedMetadata:
    info = extract_pdf_docinfo(pdf_path)
    text = extract_pdf_text_first_pages(pdf_path, max_pages=2)

    md = ExtractedMetadata()

    title = info.get("/Title") or info.get("Title")
    if title:
        title = title.strip()
        if len(title) >= 6 and title.lower() not in {"untitled", "unknown"}:
            md.title = title

    author = info.get("/Author") or info.get("Author")
    if author and author.strip():
        md.authors = author.strip()

    doi = None
    for src in [text, " ".join(info.values())]:
        m = DOI_RE.search(src or "")
        if m:
            doi = m.group(1).strip().rstrip(".")
            break
    if doi:
        md.doi = doi

    year = None
    top = (text or "")[:4000]
    ym = re.search(r"\b(19\d{2}|20\d{2})\b", top)
    if ym:
        year = ym.group(1)
    md.year = year

    if not md.title:
        lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
        cleaned = []
        for ln in lines[:30]:
            if len(ln) < 6:
                continue
            if ln.lower().startswith(("doi:", "abstract", "keywords", "journal", "volume", "issn")):
                continue
            if re.fullmatch(r"(19\d{2}|20\d{2})", ln):
                continue
            cleaned.append(ln)
        if cleaned:
            md.title = max(cleaned[:8], key=len)[:300].strip()

    if not md.authors:
        lines = [ln.strip() for ln in (text or "").splitlines() if ln.strip()]
        if md.title and lines:
            try:
                idx = lines.index(md.title)
            except ValueError:
                idx = 0
            candidate_lines = lines[idx + 1: idx + 4]
            for ln in candidate_lines:
                if "abstract" in ln.lower():
                    continue
                if len(ln) < 5:
                    continue
                if ln.count(",") >= 1 and len(ln) <= 200:
                    md.authors = ln
                    break

    return md


# =========================
# Crossref enrichment (optional)
# =========================
CROSSREF_BASE = "https://api.crossref.org/works"


def crossref_message_to_md(msg: dict) -> ExtractedMetadata:
    md = ExtractedMetadata()
    titles = msg.get("title") or []
    md.title = titles[0] if titles else None

    year = None
    issued = msg.get("issued", {}).get("date-parts")
    if issued and issued[0] and issued[0][0]:
        year = str(issued[0][0])
    md.year = year

    md.doi = msg.get("DOI")

    cont = msg.get("container-title") or []
    md.journal = cont[0] if cont else None

    md.volume = str(msg.get("volume")) if msg.get("volume") else None
    md.issue = str(msg.get("issue")) if msg.get("issue") else None
    md.pages = str(msg.get("page")) if msg.get("page") else None
    md.publisher = msg.get("publisher")
    md.url = msg.get("URL")

    auth = msg.get("author") or []
    a_parts = []
    for a in auth:
        family = (a.get("family") or "").strip()
        given = (a.get("given") or "").strip()
        if family and given:
            a_parts.append(f"{family}, {given}")
        elif family:
            a_parts.append(family)
        elif given:
            a_parts.append(given)
    md.authors = "; ".join(a_parts) if a_parts else None

    typ = (msg.get("type") or "").lower()
    if "journal-article" in typ or "article" in typ:
        md.source_type = "JournalArticle"
    elif "proceedings" in typ or "conference" in typ:
        md.source_type = "ConferenceProceedings"
    elif "book" in typ:
        md.source_type = "Book"
    else:
        md.source_type = "JournalArticle"

    return md


def crossref_enrich_by_doi(doi: str, timeout: int = 10) -> Optional[ExtractedMetadata]:
    if not requests:
        return None
    doi = (doi or "").strip()
    if not doi:
        return None
    url = f"{CROSSREF_BASE}/{doi}"
    try:
        r = requests.get(url, timeout=timeout, headers={"User-Agent": f"{APP_NAME}/1.0"})
        if r.status_code != 200:
            return None
        data = r.json().get("message", {})
        return crossref_message_to_md(data)
    except Exception:
        return None


def crossref_search_by_title(title: str, first_author: Optional[str], timeout: int = 10) -> Optional[ExtractedMetadata]:
    if not requests:
        return None
    title = (title or "").strip()
    if not title:
        return None
    params = {"query.title": title, "rows": 5}
    if first_author:
        params["query.author"] = first_author
    try:
        r = requests.get(CROSSREF_BASE, params=params, timeout=timeout, headers={"User-Agent": f"{APP_NAME}/1.0"})
        if r.status_code != 200:
            return None
        items = r.json().get("message", {}).get("items", []) or []
        if not items:
            return None
        best = None
        best_score = -1
        t0 = norm_text(title)
        for it in items:
            t1 = norm_text(" ".join(it.get("title", []) or []))
            score = len(set(t0.split()) & set(t1.split()))
            if score > best_score:
                best_score = score
                best = it
        if not best:
            return None
        return crossref_message_to_md(best)
    except Exception:
        return None


# =========================
# Word Sources.xml generation
# =========================
def parse_authors_word(authors_str: str) -> ET.Element:
    outer = ET.Element(qn("Author"))
    inner = ET.SubElement(outer, qn("Author"))
    name_list = ET.SubElement(inner, qn("NameList"))

    for a in split_authors(authors_str or ""):
        last, first = author_last_first(a)
        person = ET.SubElement(name_list, qn("Person"))
        if last:
            ET.SubElement(person, qn("Last")).text = last
        if first:
            ET.SubElement(person, qn("First")).text = first

    return outer


def put_xml(parent: ET.Element, tag: str, value) -> None:
    if value is None:
        return
    v = str(value).strip()
    if not v or v.lower() == "nan":
        return
    ET.SubElement(parent, qn(tag)).text = v


def compose_pages(pages, start, end):
    if pages:
        pages = str(pages).strip()
        if "-" in pages:
            p1, p2 = [p.strip() for p in pages.split("-", 1)]
            return pages, (p1 or None), (p2 or None)
        return pages, None, None
    if start and end:
        return f"{start}-{end}", start, end
    if start and not end:
        return str(start).strip(), str(start).strip(), None
    return None, None, None


def export_sources_xml_from_rows(rows: List[dict], output_xml: str) -> None:
    sources = ET.Element(qn("Sources"), {"SelectedStyle": ""})
    sources.set("xmlns", BIB_NS)

    for r in rows:
        src = ET.SubElement(sources, qn("Source"))
        put_xml(src, "Tag", r.get("tag") or f"REF_{uuid.uuid4().hex[:8]}")
        put_xml(src, "SourceType", r.get("source_type") or "JournalArticle")
        put_xml(src, "Guid", r.get("guid") or ("{" + str(uuid.uuid4()).upper() + "}"))

        src.append(parse_authors_word(r.get("authors") or ""))

        put_xml(src, "Title", r.get("title"))
        put_xml(src, "Year", r.get("year"))
        put_xml(src, "JournalName", r.get("journal"))
        put_xml(src, "Volume", r.get("volume"))
        put_xml(src, "Issue", r.get("issue"))

        pages, sp, ep = compose_pages(r.get("pages"), r.get("start_page"), r.get("end_page"))
        put_xml(src, "Pages", pages)
        put_xml(src, "StartPage", sp)
        put_xml(src, "EndPage", ep)

        put_xml(src, "DOI", r.get("doi"))
        put_xml(src, "StandardNumber", r.get("standard_number") or r.get("doi") or r.get("issn") or r.get("isbn"))
        put_xml(src, "URL", r.get("url"))

        put_xml(src, "Publisher", r.get("publisher"))
        put_xml(src, "Keywords", r.get("keywords"))
        put_xml(src, "Comments", r.get("abstract"))
        put_xml(src, "Language", r.get("language"))

    ET.ElementTree(sources).write(output_xml, encoding="utf-8", xml_declaration=True)


def merge_sources_xml(existing_xml: str, new_xml: str, merged_out: str) -> int:
    def load_sources(path):
        tree = ET.parse(path)
        root = tree.getroot()
        sources = root.findall(f".//{qn('Source')}")
        return tree, root, sources

    et1, r1, s1 = load_sources(existing_xml)
    et2, _, s2 = load_sources(new_xml)

    def key_of(src):
        doi = src.findtext(qn("DOI")) or ""
        title = src.findtext(qn("Title")) or ""
        year = src.findtext(qn("Year")) or ""
        if doi.strip():
            return ("doi", doi.strip().lower())
        return ("ty", norm_text(title), year.strip())

    existing_keys = {key_of(x) for x in s1}
    added = 0
    for src in s2:
        k = key_of(src)
        if k in existing_keys:
            continue
        r1.append(src)
        existing_keys.add(k)
        added += 1

    et1.write(merged_out, encoding="utf-8", xml_declaration=True)
    return added


# =========================
# SQLite DB
# =========================
SCHEMA = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS projects (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  base_folder TEXT NOT NULL,
  created_at INTEGER NOT NULL
);

CREATE TABLE IF NOT EXISTS items (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  project_id INTEGER NOT NULL,
  tag TEXT,
  guid TEXT,
  source_type TEXT,
  title TEXT,
  year TEXT,
  journal TEXT,
  volume TEXT,
  issue TEXT,
  pages TEXT,
  start_page TEXT,
  end_page TEXT,
  doi TEXT,
  url TEXT,
  publisher TEXT,
  keywords TEXT,
  abstract TEXT,
  language TEXT,
  issn TEXT,
  isbn TEXT,
  key_doi TEXT,
  key_ty TEXT,
  created_at INTEGER NOT NULL,
  updated_at INTEGER NOT NULL,
  FOREIGN KEY(project_id) REFERENCES projects(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS authors (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_id INTEGER NOT NULL,
  last TEXT,
  first TEXT,
  order_index INTEGER NOT NULL,
  FOREIGN KEY(item_id) REFERENCES items(id) ON DELETE CASCADE
);

CREATE TABLE IF NOT EXISTS files (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  item_id INTEGER NOT NULL,
  original_path TEXT,
  stored_path TEXT NOT NULL,
  sha256 TEXT NOT NULL,
  file_size INTEGER NOT NULL,
  added_at INTEGER NOT NULL,
  FOREIGN KEY(item_id) REFERENCES items(id) ON DELETE CASCADE
);

CREATE INDEX IF NOT EXISTS idx_items_project ON items(project_id);
CREATE INDEX IF NOT EXISTS idx_items_doi ON items(key_doi);
CREATE INDEX IF NOT EXISTS idx_items_ty ON items(key_ty);
CREATE INDEX IF NOT EXISTS idx_files_sha ON files(sha256);
"""


class LibraryDB:
    def __init__(self, db_path: Path):
        self.db_path = Path(db_path)
        self.conn = sqlite3.connect(str(self.db_path))
        self.conn.execute("PRAGMA foreign_keys=ON;")
        self.conn.executescript(SCHEMA)
        self.conn.commit()

    def close(self):
        try:
            self.conn.close()
        except Exception:
            pass

    def list_projects(self) -> List[dict]:
        cur = self.conn.execute("SELECT id, name, base_folder FROM projects ORDER BY name COLLATE NOCASE;")
        return [{"id": r[0], "name": r[1], "base_folder": r[2]} for r in cur.fetchall()]

    def create_project(self, name: str, base_folder: Path) -> int:
        now = int(time.time())
        cur = self.conn.execute(
            "INSERT INTO projects(name, base_folder, created_at) VALUES(?,?,?);",
            (name.strip(), str(base_folder), now),
        )
        self.conn.commit()
        return int(cur.lastrowid)

    def delete_project(self, project_id: int) -> None:
        self.conn.execute("DELETE FROM projects WHERE id=?;", (project_id,))
        self.conn.commit()

    def rename_project(self, project_id: int, new_name: str) -> None:
        self.conn.execute("UPDATE projects SET name=? WHERE id=?;", (new_name.strip(), project_id))
        self.conn.commit()

    def update_project_folder(self, project_id: int, folder: Path) -> None:
        self.conn.execute("UPDATE projects SET base_folder=? WHERE id=?;", (str(folder), project_id))
        self.conn.commit()

    def list_items(self, project_id: int, search: str = "") -> List[dict]:
        q = """
        SELECT id, authors_str, year, title, journal, doi, stored_path
        FROM (
          SELECT i.id AS id,
                 COALESCE((SELECT GROUP_CONCAT(last || CASE WHEN first IS NOT NULL AND first<>'' THEN ', '||first ELSE '' END, '; ')
                           FROM authors a WHERE a.item_id=i.id ORDER BY a.order_index), '') AS authors_str,
                 i.year AS year, i.title AS title, i.journal AS journal, i.doi AS doi,
                 (SELECT f.stored_path FROM files f WHERE f.item_id=i.id ORDER BY f.id DESC LIMIT 1) AS stored_path
          FROM items i
          WHERE i.project_id=?
        )
        """
        params = [project_id]
        if search.strip():
            s = f"%{search.strip()}%"
            q += " WHERE (title LIKE ? OR authors_str LIKE ? OR year LIKE ? OR journal LIKE ? OR doi LIKE ?)"
            params += [s, s, s, s, s]
        q += " ORDER BY year DESC, title COLLATE NOCASE;"
        cur = self.conn.execute(q, params)
        out = []
        for r in cur.fetchall():
            out.append(
                {
                    "id": r[0],
                    "authors": r[1],
                    "year": r[2],
                    "title": r[3],
                    "journal": r[4],
                    "doi": r[5],
                    "stored_path": r[6],
                }
            )
        return out

    def get_item_full(self, item_id: int) -> dict:
        cur = self.conn.execute(
            """
          SELECT id, project_id, tag, guid, source_type, title, year, journal, volume, issue,
                 pages, start_page, end_page, doi, url, publisher, keywords, abstract, language,
                 issn, isbn
          FROM items WHERE id=?;
        """,
            (item_id,),
        )
        r = cur.fetchone()
        if not r:
            raise KeyError("Item not found")
        keys = [
            "id",
            "project_id",
            "tag",
            "guid",
            "source_type",
            "title",
            "year",
            "journal",
            "volume",
            "issue",
            "pages",
            "start_page",
            "end_page",
            "doi",
            "url",
            "publisher",
            "keywords",
            "abstract",
            "language",
            "issn",
            "isbn",
        ]
        item = dict(zip(keys, r))
        cur = self.conn.execute(
            "SELECT last, first, order_index FROM authors WHERE item_id=? ORDER BY order_index;",
            (item_id,),
        )
        item["authors_list"] = [{"last": a[0], "first": a[1], "order_index": a[2]} for a in cur.fetchall()]
        cur = self.conn.execute("SELECT stored_path, sha256, file_size FROM files WHERE item_id=? ORDER BY id DESC;", (item_id,))
        item["files"] = [{"stored_path": f[0], "sha256": f[1], "file_size": f[2]} for f in cur.fetchall()]
        return item

    def update_item_fields(self, item_id: int, fields: dict) -> None:
        allowed = {
            "source_type",
            "title",
            "year",
            "journal",
            "volume",
            "issue",
            "pages",
            "start_page",
            "end_page",
            "doi",
            "url",
            "publisher",
            "keywords",
            "abstract",
            "language",
            "issn",
            "isbn",
            "tag",
        }
        sets = []
        params = []
        for k, v in fields.items():
            if k not in allowed:
                continue
            sets.append(f"{k}=?")
            params.append(v)
        if not sets:
            return
        params.append(int(time.time()))
        params.append(item_id)
        self.conn.execute(f"UPDATE items SET {', '.join(sets)}, updated_at=? WHERE id=?;", params)
        self.conn.commit()
        self.recompute_keys(item_id)

    def replace_authors_from_string(self, item_id: int, authors_str: str) -> None:
        self.conn.execute("DELETE FROM authors WHERE item_id=?;", (item_id,))
        authors = split_authors(authors_str or "")
        for idx, a in enumerate(authors):
            last, first = author_last_first(a)
            self.conn.execute(
                "INSERT INTO authors(item_id,last,first,order_index) VALUES(?,?,?,?);",
                (item_id, last, first, idx),
            )
        self.conn.commit()
        self.recompute_keys(item_id)

    def recompute_keys(self, item_id: int) -> None:
        cur = self.conn.execute("SELECT doi, title, year FROM items WHERE id=?;", (item_id,))
        r = cur.fetchone()
        if not r:
            return
        doi, title, year = r
        cur = self.conn.execute(
            "SELECT last, first FROM authors WHERE item_id=? ORDER BY order_index LIMIT 1;",
            (item_id,),
        )
        a = cur.fetchone()
        first_author = ""
        if a:
            last, first = a
            if last and first:
                first_author = f"{last}, {first}"
            else:
                first_author = last or first or ""
        key_doi, key_ty = make_keys(doi, title, year, first_author)
        self.conn.execute(
            "UPDATE items SET key_doi=?, key_ty=?, updated_at=? WHERE id=?;",
            (key_doi, key_ty, int(time.time()), item_id),
        )
        self.conn.commit()

    def find_duplicate_by_doi_or_ty(self, project_id: int, doi: str, title: str, year: str, authors: str) -> Optional[int]:
        doi = (doi or "").strip().lower()
        if doi:
            cur = self.conn.execute("SELECT id FROM items WHERE project_id=? AND key_doi=? LIMIT 1;", (project_id, doi))
            r = cur.fetchone()
            if r:
                return int(r[0])

        first_author = split_authors(authors or "")
        fa = norm_text(first_author[0] if first_author else "")
        ty = f"{norm_text(title or '')}|{(year or '').strip()}|{fa}"
        cur = self.conn.execute("SELECT id FROM items WHERE project_id=? AND key_ty=? LIMIT 1;", (project_id, ty))
        r = cur.fetchone()
        if r:
            return int(r[0])
        return None

    def insert_item_with_file(self, project_id: int, md: ExtractedMetadata, stored_pdf: Path, original_path: Path) -> int:
        now = int(time.time())
        guid = "{" + str(uuid.uuid4()).upper() + "}"
        tag = f"REF_{uuid.uuid4().hex[:8]}"

        authors_str = md.authors or ""
        dup_id = self.find_duplicate_by_doi_or_ty(project_id, md.doi or "", md.title or "", md.year or "", authors_str)

        sha = compute_sha256(stored_pdf)
        size = stored_pdf.stat().st_size

        if dup_id:
            self.conn.execute(
                "INSERT INTO files(item_id, original_path, stored_path, sha256, file_size, added_at) VALUES(?,?,?,?,?,?);",
                (dup_id, str(original_path), str(stored_pdf), sha, size, now),
            )
            self.conn.commit()
            return dup_id

        key_doi, key_ty = make_keys(md.doi, md.title, md.year, authors_str)

        cur = self.conn.execute(
            """
            INSERT INTO items(
              project_id, tag, guid, source_type, title, year, journal, volume, issue,
              pages, start_page, end_page, doi, url, publisher, keywords, abstract, language,
              issn, isbn, key_doi, key_ty, created_at, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?);
        """,
            (
                project_id,
                tag,
                guid,
                md.source_type,
                md.title,
                md.year,
                md.journal,
                md.volume,
                md.issue,
                md.pages,
                None,
                None,
                md.doi,
                md.url,
                md.publisher,
                md.keywords,
                md.abstract,
                md.language,
                None,
                None,
                key_doi,
                key_ty,
                now,
                now,
            ),
        )
        item_id = int(cur.lastrowid)

        for idx, a in enumerate(split_authors(authors_str)):
            last, first = author_last_first(a)
            self.conn.execute("INSERT INTO authors(item_id,last,first,order_index) VALUES(?,?,?,?);", (item_id, last, first, idx))

        self.conn.execute(
            "INSERT INTO files(item_id, original_path, stored_path, sha256, file_size, added_at) VALUES(?,?,?,?,?,?);",
            (item_id, str(original_path), str(stored_pdf), sha, size, now),
        )

        self.conn.commit()
        return item_id

    def delete_item(self, item_id: int, delete_file: bool = False) -> None:
        if delete_file:
            cur = self.conn.execute("SELECT stored_path FROM files WHERE item_id=?;", (item_id,))
            for (p,) in cur.fetchall():
                try:
                    Path(p).unlink(missing_ok=True)
                except Exception:
                    pass
        self.conn.execute("DELETE FROM items WHERE id=?;", (item_id,))
        self.conn.commit()

    def export_project_sources_rows(self, project_id: int) -> List[dict]:
        cur = self.conn.execute(
            """
          SELECT i.id, i.tag, i.guid, i.source_type, i.title, i.year, i.journal, i.volume, i.issue,
                 i.pages, i.start_page, i.end_page, i.doi, i.url, i.publisher, i.keywords, i.abstract,
                 i.language, i.issn, i.isbn
          FROM items i WHERE i.project_id=? ORDER BY i.year DESC, i.title COLLATE NOCASE;
        """,
            (project_id,),
        )
        rows = []
        for r in cur.fetchall():
            item_id = r[0]
            cur2 = self.conn.execute("SELECT last, first FROM authors WHERE item_id=? ORDER BY order_index;", (item_id,))
            auth_parts = []
            for last, first in cur2.fetchall():
                last = (last or "").strip()
                first = (first or "").strip()
                if last and first:
                    auth_parts.append(f"{last}, {first}")
                elif last:
                    auth_parts.append(last)
                elif first:
                    auth_parts.append(first)
            authors_str = "; ".join(auth_parts)

            rows.append(
                {
                    "tag": r[1],
                    "guid": r[2],
                    "source_type": r[3],
                    "authors": authors_str,
                    "title": r[4],
                    "year": r[5],
                    "journal": r[6],
                    "volume": r[7],
                    "issue": r[8],
                    "pages": r[9],
                    "start_page": r[10],
                    "end_page": r[11],
                    "doi": r[12],
                    "url": r[13],
                    "publisher": r[14],
                    "keywords": r[15],
                    "abstract": r[16],
                    "language": r[17],
                    "issn": r[18],
                    "isbn": r[19],
                    "standard_number": r[12] or r[18] or r[19],
                }
            )
        return rows


def make_keys(doi, title, year, authors):
    doi_key = (doi or "").strip().lower()
    if doi_key:
        return doi_key, ""
    first_author = split_authors(authors or "")
    fa = norm_text(first_author[0] if first_author else "")
    ty = f"{norm_text(title or '')}|{(year or '').strip()}|{fa}"
    return "", ty


# =========================
# File storage rules
# =========================
def build_project_paths(project_folder: Path) -> dict:
    pdfs = project_folder / "PDFs"
    exports = project_folder / "Exports"
    pdfs.mkdir(parents=True, exist_ok=True)
    exports.mkdir(parents=True, exist_ok=True)
    return {"pdfs": pdfs, "exports": exports}


def build_renamed_filename(md: ExtractedMetadata) -> str:
    # author-year-title.pdf (hyphen-separated)
    authors = split_authors(md.authors or "")
    first_author_last = "Anon"
    if authors:
        last, _first = author_last_first(authors[0])
        first_author_last = last or sanitize_filename(authors[0]).split(" ")[0] or "Anon"

    year = (md.year or "n.d.").strip()
    title = short_title(md.title or "untitled")

    return f"{sanitize_filename(first_author_last)}-{sanitize_filename(year)}-{sanitize_filename(title)}.pdf"


# =========================
# Worker thread for ingestion (thread-local SQLite connection)
# =========================
class IngestResult(QObject):
    progress = Signal(int, int, str)  # done, total, message
    finished = Signal(list, list)     # added_item_ids, errors


class IngestWorker(QThread):
    def __init__(self, db_path: Path, project: dict, pdf_paths: List[Path], online_enrich: bool):
        super().__init__()
        self.db_path = Path(db_path)
        self.project = project
        self.pdf_paths = pdf_paths
        self.online_enrich = online_enrich
        self.signals = IngestResult()

    def run(self):
        # IMPORTANT: DB connection created inside this thread
        db = LibraryDB(self.db_path)

        added_ids = []
        errors = []
        total = len(self.pdf_paths)

        project_folder = Path(self.project["base_folder"])
        paths = build_project_paths(project_folder)
        pdf_store = paths["pdfs"]

        for i, src in enumerate(self.pdf_paths, start=1):
            try:
                md = heuristic_extract_from_pdf(src)

                if self.online_enrich:
                    enriched = None
                    if md.doi:
                        enriched = crossref_enrich_by_doi(md.doi)
                    if not enriched and md.title:
                        a0 = split_authors(md.authors or "")
                        enriched = crossref_search_by_title(md.title, a0[0] if a0 else None)
                    if enriched:
                        md = ExtractedMetadata(
                            title=enriched.title or md.title,
                            authors=enriched.authors or md.authors,
                            year=enriched.year or md.year,
                            journal=enriched.journal or md.journal,
                            volume=enriched.volume or md.volume,
                            issue=enriched.issue or md.issue,
                            pages=enriched.pages or md.pages,
                            doi=enriched.doi or md.doi,
                            url=enriched.url or md.url,
                            abstract=enriched.abstract or md.abstract,
                            keywords=enriched.keywords or md.keywords,
                            publisher=enriched.publisher or md.publisher,
                            language=enriched.language or md.language,
                            source_type=enriched.source_type or md.source_type,
                        )

                dest = ensure_unique_path(pdf_store / build_renamed_filename(md))
                shutil.copy2(src, dest)

                item_id = db.insert_item_with_file(
                    project_id=self.project["id"],
                    md=md,
                    stored_pdf=dest,
                    original_path=src
                )
                added_ids.append(item_id)
                self.signals.progress.emit(i, total, f"Imported: {src.name}")

            except Exception as e:
                errors.append(f"{src}: {e}")
                self.signals.progress.emit(i, total, f"Error: {src.name}")

        db.close()
        self.signals.finished.emit(added_ids, errors)


# =========================
# Edit dialog
# =========================
class EditItemDialog(QDialog):
    def __init__(self, parent: QWidget, item: dict):
        super().__init__(parent)
        self.setWindowTitle("Edit reference")
        self.item = item
        self.updated_fields = {}
        self.updated_authors = None

        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.e_authors = QLineEdit(self._authors_as_string())
        self.e_title = QLineEdit(item.get("title") or "")
        self.e_year = QLineEdit(item.get("year") or "")
        self.e_journal = QLineEdit(item.get("journal") or "")
        self.e_volume = QLineEdit(item.get("volume") or "")
        self.e_issue = QLineEdit(item.get("issue") or "")
        self.e_pages = QLineEdit(item.get("pages") or "")
        self.e_doi = QLineEdit(item.get("doi") or "")
        self.e_url = QLineEdit(item.get("url") or "")
        self.e_publisher = QLineEdit(item.get("publisher") or "")
        self.e_keywords = QLineEdit(item.get("keywords") or "")
        self.e_language = QLineEdit(item.get("language") or "")
        self.e_tag = QLineEdit(item.get("tag") or "")

        form.addRow("Authors (semicolon-separated)", self.e_authors)
        form.addRow("Title", self.e_title)
        form.addRow("Year", self.e_year)
        form.addRow("Journal", self.e_journal)
        form.addRow("Volume", self.e_volume)
        form.addRow("Issue", self.e_issue)
        form.addRow("Pages", self.e_pages)
        form.addRow("DOI", self.e_doi)
        form.addRow("URL", self.e_url)
        form.addRow("Publisher", self.e_publisher)
        form.addRow("Keywords", self.e_keywords)
        form.addRow("Language", self.e_language)
        form.addRow("Tag (Word)", self.e_tag)

        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _authors_as_string(self) -> str:
        parts = []
        for a in self.item.get("authors_list", []):
            last = (a.get("last") or "").strip()
            first = (a.get("first") or "").strip()
            if last and first:
                parts.append(f"{last}, {first}")
            elif last:
                parts.append(last)
            elif first:
                parts.append(first)
        return "; ".join(parts)

    def accept(self):
        self.updated_authors = self.e_authors.text().strip()
        self.updated_fields = {
            "title": self.e_title.text().strip(),
            "year": self.e_year.text().strip(),
            "journal": self.e_journal.text().strip(),
            "volume": self.e_volume.text().strip(),
            "issue": self.e_issue.text().strip(),
            "pages": self.e_pages.text().strip(),
            "doi": self.e_doi.text().strip(),
            "url": self.e_url.text().strip(),
            "publisher": self.e_publisher.text().strip(),
            "keywords": self.e_keywords.text().strip(),
            "language": self.e_language.text().strip(),
            "tag": self.e_tag.text().strip(),
        }
        super().accept()


# =========================
# Main UI
# =========================
class DropTable(QTableWidget):
    dropped_files = Signal(list)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        event.acceptProposedAction()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        paths = []
        for u in urls:
            p = Path(u.toLocalFile())
            if p.is_file() and p.suffix.lower() == ".pdf":
                paths.append(p)
        if paths:
            self.dropped_files.emit(paths)
        event.acceptProposedAction()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Citation Library (Projects + PDFs → Sources.xml)")
        self.cfg = load_config()

        self.library_dir = Path(self.cfg.get("library_dir", str(DEFAULT_LIBRARY_DIR)))
        self.library_dir.mkdir(parents=True, exist_ok=True)

        self.db = LibraryDB(self.library_dir / "library.db")
        self.current_project: Optional[dict] = None
        self.worker: Optional[IngestWorker] = None

        self._build_ui()
        self._load_projects()

    def closeEvent(self, event):
        self.db.close()
        return super().closeEvent(event)

    def _build_ui(self):
        menubar = self.menuBar()
        file_menu = menubar.addMenu("File")

        act_set_library = QAction("Set library folder…", self)
        act_set_library.triggered.connect(self.set_library_folder)
        file_menu.addAction(act_set_library)

        act_quit = QAction("Quit", self)
        act_quit.triggered.connect(self.close)
        file_menu.addAction(act_quit)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        top = QHBoxLayout()
        self.lbl_project = QLabel("Project: (none)")
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search in current project…")
        self.search.textChanged.connect(self.refresh_items)

        self.chk_online = QCheckBox("Online enrichment (Crossref)")
        self.chk_online.setChecked(bool(self.cfg.get("online_enrichment", True)))
        self.chk_online.stateChanged.connect(self._save_online_setting)

        btn_add = QPushButton("Add PDFs…")
        btn_add.clicked.connect(self.add_pdfs_dialog)

        btn_export = QPushButton("Export Sources.xml")
        btn_export.clicked.connect(self.export_sources_xml)

        btn_merge = QPushButton("Merge into existing Sources.xml…")
        btn_merge.clicked.connect(self.merge_sources_xml_ui)

        top.addWidget(self.lbl_project, 2)
        top.addWidget(self.search, 4)
        top.addWidget(self.chk_online, 2)
        top.addWidget(btn_add, 1)
        top.addWidget(btn_export, 1)
        top.addWidget(btn_merge, 2)
        root.addLayout(top)

        splitter = QSplitter(Qt.Horizontal)
        root.addWidget(splitter, 1)

        left = QWidget()
        left_layout = QVBoxLayout(left)
        self.projects_list = QListWidget()
        self.projects_list.itemSelectionChanged.connect(self.on_project_selected)
        self.projects_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.projects_list.customContextMenuRequested.connect(self.projects_context_menu)

        btn_new = QPushButton("New project…")
        btn_new.clicked.connect(self.create_project_ui)

        left_layout.addWidget(QLabel("Projects"))
        left_layout.addWidget(self.projects_list, 1)
        left_layout.addWidget(btn_new)

        right = QWidget()
        right_layout = QVBoxLayout(right)

        self.table = DropTable(0, 6)
        self.table.setAcceptDrops(True)
        self.table.setDragDropMode(QTableWidget.DropOnly)
        self.table.dropped_files.connect(self.ingest_pdfs)
        self.table.setHorizontalHeaderLabels(["Year", "Authors", "Title", "Journal", "DOI", "PDF"])
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self.items_context_menu)

        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.progress.setVisible(False)

        right_layout.addWidget(QLabel("Drag & drop PDFs here (or use Add PDFs…)"))
        right_layout.addWidget(self.table, 1)
        right_layout.addWidget(self.progress)

        splitter.addWidget(left)
        splitter.addWidget(right)
        splitter.setSizes([260, 900])

    def _save_online_setting(self):
        self.cfg["online_enrichment"] = bool(self.chk_online.isChecked())
        save_config(self.cfg)

    # ---------- Projects ----------
    def _load_projects(self):
        self.projects_list.clear()
        projects = self.db.list_projects()
        for p in projects:
            it = QListWidgetItem(p["name"])
            it.setData(Qt.UserRole, p)
            self.projects_list.addItem(it)
        if projects:
            self.projects_list.setCurrentRow(0)

    def on_project_selected(self):
        items = self.projects_list.selectedItems()
        if not items:
            self.current_project = None
            self.lbl_project.setText("Project: (none)")
            self.refresh_items()
            return
        p = items[0].data(Qt.UserRole)
        self.current_project = p
        self.lbl_project.setText(f"Project: {p['name']}")
        build_project_paths(Path(p["base_folder"]))
        self.refresh_items()

    def create_project_ui(self):
        name, ok = QInputDialog.getText(self, "New project", "Project name:")
        if not ok or not name.strip():
            return
        project_root = self.library_dir / "Projects" / sanitize_filename(name.strip(), max_len=80)
        project_root.mkdir(parents=True, exist_ok=True)
        build_project_paths(project_root)
        try:
            self.db.create_project(name.strip(), project_root)
        except sqlite3.IntegrityError:
            QMessageBox.warning(self, "Error", "Project name already exists.")
            return
        self._load_projects()

    def projects_context_menu(self, pos):
        item = self.projects_list.itemAt(pos)
        if not item:
            return
        p = item.data(Qt.UserRole)
        menu = QMenu(self)
        act_rename = menu.addAction("Rename…")
        act_set_folder = menu.addAction("Set project folder…")
        act_delete = menu.addAction("Delete project…")
        action = menu.exec(self.projects_list.mapToGlobal(pos))
        if action == act_rename:
            new_name, ok = QInputDialog.getText(self, "Rename project", "New name:", text=p["name"])
            if ok and new_name.strip():
                try:
                    self.db.rename_project(p["id"], new_name.strip())
                except sqlite3.IntegrityError:
                    QMessageBox.warning(self, "Error", "Project name already exists.")
                self._load_projects()
        elif action == act_set_folder:
            folder = QFileDialog.getExistingDirectory(self, "Select project folder", p["base_folder"])
            if folder:
                folder_p = Path(folder)
                folder_p.mkdir(parents=True, exist_ok=True)
                build_project_paths(folder_p)
                self.db.update_project_folder(p["id"], folder_p)
                self._load_projects()
        elif action == act_delete:
            resp = QMessageBox.question(self, "Delete project", "Delete project from database?\n\nFiles on disk are not deleted.")
            if resp == QMessageBox.Yes:
                self.db.delete_project(p["id"])
                self._load_projects()

    def set_library_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select library folder", str(self.library_dir))
        if not folder:
            return
        new_dir = Path(folder)
        new_dir.mkdir(parents=True, exist_ok=True)
        resp = QMessageBox.question(
            self,
            "Switch library folder",
            "Switching the library folder will use a different library.db.\n\nContinue?",
        )
        if resp != QMessageBox.Yes:
            return
        self.db.close()
        self.library_dir = new_dir
        self.cfg["library_dir"] = str(new_dir)
        save_config(self.cfg)
        self.db = LibraryDB(self.library_dir / "library.db")
        self._load_projects()

    # ---------- Items ----------
    def refresh_items(self):
        self.table.setRowCount(0)
        if not self.current_project:
            return
        rows = self.db.list_items(self.current_project["id"], search=self.search.text().strip())
        self.table.setRowCount(len(rows))
        for i, r in enumerate(rows):
            self.table.setItem(i, 0, QTableWidgetItem(r.get("year") or ""))
            self.table.setItem(i, 1, QTableWidgetItem(r.get("authors") or ""))
            self.table.setItem(i, 2, QTableWidgetItem(r.get("title") or ""))
            self.table.setItem(i, 3, QTableWidgetItem(r.get("journal") or ""))
            self.table.setItem(i, 4, QTableWidgetItem(r.get("doi") or ""))
            self.table.setItem(i, 5, QTableWidgetItem(Path(r.get("stored_path") or "").name if r.get("stored_path") else ""))
            self.table.item(i, 0).setData(Qt.UserRole, r["id"])
        self.table.resizeColumnsToContents()

    def selected_item_id(self) -> Optional[int]:
        sel = self.table.selectionModel().selectedRows()
        if not sel:
            return None
        row = sel[0].row()
        it = self.table.item(row, 0)
        return it.data(Qt.UserRole) if it else None

    def items_context_menu(self, pos):
        item_id = self.selected_item_id()
        if not item_id:
            return
        menu = QMenu(self)
        act_edit = menu.addAction("Edit metadata…")
        act_delete = menu.addAction("Delete item…")
        action = menu.exec(self.table.mapToGlobal(pos))
        if action == act_edit:
            self.edit_item(item_id)
        elif action == act_delete:
            self.delete_item_ui(item_id)

    def edit_item(self, item_id: int):
        item = self.db.get_item_full(item_id)
        dlg = EditItemDialog(self, item)
        if dlg.exec() != QDialog.Accepted:
            return
        self.db.update_item_fields(item_id, dlg.updated_fields)
        self.db.replace_authors_from_string(item_id, dlg.updated_authors or "")
        self.refresh_items()

    def delete_item_ui(self, item_id: int):
        msg = QMessageBox(self)
        msg.setWindowTitle("Delete item")
        msg.setText("Delete item from database?")
        msg.setInformativeText("Choose whether to also delete the stored PDF files.")
        btn_db_only = msg.addButton("Delete DB only", QMessageBox.AcceptRole)
        btn_with_files = msg.addButton("Delete DB + files", QMessageBox.DestructiveRole)
        msg.addButton("Cancel", QMessageBox.RejectRole)
        msg.exec()
        clicked = msg.clickedButton()
        if clicked == btn_db_only:
            self.db.delete_item(item_id, delete_file=False)
            self.refresh_items()
        elif clicked == btn_with_files:
            self.db.delete_item(item_id, delete_file=True)
            self.refresh_items()

    # ---------- Ingest ----------
    def add_pdfs_dialog(self):
        if not self.current_project:
            QMessageBox.warning(self, "No project", "Create/select a project first.")
            return
        files, _ = QFileDialog.getOpenFileNames(self, "Select PDF files", str(Path.home()), "PDF Files (*.pdf)")
        if not files:
            return
        self.ingest_pdfs([Path(f) for f in files])

    def ingest_pdfs(self, pdfs: List[Path]):
        if not self.current_project:
            QMessageBox.warning(self, "No project", "Create/select a project first.")
            return
        pdfs = [p for p in pdfs if p.exists() and p.suffix.lower() == ".pdf"]
        if not pdfs:
            return

        self.progress.setVisible(True)
        self.progress.setValue(0)
        self.progress.setMaximum(len(pdfs))

        # IMPORTANT: pass db_path only (thread-safe)
        self.worker = IngestWorker(
            db_path=self.db.db_path,
            project=self.current_project,
            pdf_paths=pdfs,
            online_enrich=bool(self.chk_online.isChecked()),
        )
        self.worker.signals.progress.connect(self._on_ingest_progress)
        self.worker.signals.finished.connect(self._on_ingest_finished)
        self.worker.start()

    def _on_ingest_progress(self, done: int, total: int, message: str):
        self.progress.setMaximum(total)
        self.progress.setValue(done)
        self.progress.setFormat(f"{done}/{total}  {message}")

    def _on_ingest_finished(self, added_ids: list, errors: list):
        self.progress.setVisible(False)
        self.refresh_items()
        if errors:
            QMessageBox.warning(self, "Import completed with errors", "\n".join(errors[:15]) + ("\n…" if len(errors) > 15 else ""))
        else:
            QMessageBox.information(self, "Import completed", f"Imported {len(added_ids)} PDFs.")

    # ---------- Export ----------
    def export_sources_xml(self):
        if not self.current_project:
            QMessageBox.warning(self, "No project", "Create/select a project first.")
            return
        p_folder = Path(self.current_project["base_folder"])
        paths = build_project_paths(p_folder)
        out_path = paths["exports"] / "Sources.xml"

        rows = self.db.export_project_sources_rows(self.current_project["id"])
        if not rows:
            QMessageBox.information(self, "Nothing to export", "No references found in this project.")
            return
        try:
            export_sources_xml_from_rows(rows, str(out_path))
            QMessageBox.information(self, "Exported", f"Saved:\n{out_path}")
        except Exception as e:
            QMessageBox.critical(self, "Export failed", str(e))

    def merge_sources_xml_ui(self):
        if not self.current_project:
            QMessageBox.warning(self, "No project", "Create/select a project first.")
            return
        existing, _ = QFileDialog.getOpenFileName(self, "Select existing Sources.xml", str(Path.home()), "XML Files (*.xml)")
        if not existing:
            return
        p_folder = Path(self.current_project["base_folder"])
        paths = build_project_paths(p_folder)
        new_xml = paths["exports"] / "Sources.xml"
        merged_out = paths["exports"] / "Sources_merged.xml"

        rows = self.db.export_project_sources_rows(self.current_project["id"])
        if not rows:
            QMessageBox.information(self, "Nothing to export", "No references found in this project.")
            return
        try:
            export_sources_xml_from_rows(rows, str(new_xml))
            added = merge_sources_xml(existing, str(new_xml), str(merged_out))
            QMessageBox.information(self, "Merged", f"Saved:\n{merged_out}\n\nAdded {added} new sources.")
        except Exception as e:
            QMessageBox.critical(self, "Merge failed", str(e))


# =========================
# main
# =========================
def main():
    app = QApplication(sys.argv)
    w = MainWindow()
    w.resize(1280, 720)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
