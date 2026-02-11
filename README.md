# Citation Manager Tool  
**PDF Citation Manager with Word Sources.xml Export**

A desktop citation management application built with **Python + PySide6**, designed to:

- Drag & drop PDF articles  
- Automatically extract metadata  
- Rename and organize files  
- Structure references by project  
- Export directly to **Microsoft Word `Sources.xml`** format  

This tool is designed for researchers who want a lightweight, fully controllable alternative to Zotero.

---

## 🚀 Key Features

### 📁 Project-Based Organization
- Create multiple research projects
- Each project stores:
  - PDFs
  - Structured metadata
  - Exported bibliography files

---

### 📄 Drag & Drop PDF Import
- Drop PDFs directly into the interface
- Automatic metadata extraction:
  - Title
  - Authors
  - Year
  - Journal
  - DOI
- Heuristic parsing from PDF text
- Optional Crossref online enrichment

---

### 🏷 Automatic File Renaming
PDFs are stored as: Author-Year-Title.pdf

---

### 🔍 Duplicate Detection
Prevents duplicate references using:

- DOI matching
- Title + year + first author matching

---

### ✏ Built-in Metadata Editor
- Edit references manually
- Modify authors, journal, DOI, etc.
- Fully compatible with Word bibliography schema

---

### 📤 Microsoft Word Export
Exports a fully compliant: `Sources.xml`

Ready for:

**Word → References → Manage Sources → Browse**

Also supports merging with an existing `Sources.xml`.

---

## 🏗 Architecture

### GUI
- PySide6 (Qt for Python)

### PDF Parsing
- `pypdf` (not PyPDF2)

### Metadata Enrichment
- Crossref API (optional)

### Database
- SQLite (thread-safe worker ingestion)

### File Storage
Project/
- PDFs/
- Exports/

---

## ⚙ Installation

### 1️⃣ Install Python 3.10+

### 2️⃣ Install dependencies

```bash
pip install PySide6 pypdf requests
```
---

## ▶ Run the Application

```bash
python citation_library_app.py
```
---

## 📂 Folder Structure
```
CitationLibrary/
│
├── library.db # Main SQLite database
│
└── Projects/
  │
  ├── Project_Name_1/
  │ │
  │ ├── PDFs/ # Renamed and stored PDF files
  │ │ ├── Author-Year-Title.pdf
  │ │ └── Author-Year-Title.pdf
  │ │
  │ └── Exports/ # Generated Word bibliography files
  │   ├── Sources.xml
  │   └── Sources_merged.xml
  │
  └── Project_Name_2/
    │
    ├── PDFs/
    └── Exports/
```
---

## 🔄 Typical Workflow

1. Create project
2. Drag & drop PDFs
3. Review metadata
4. Edit if needed
5. Export Sources.xml
6. Import into Word

---

## 🎯 Why Use This Tool?

### Citation Manager Tool:

- Is fully local

- Uses transparent SQLite

- Allows complete metadata control

- Exports clean Word-native files

- Is customizable and extendable

---

## ⚠ Limitations

- PDF parsing depends on document structure

- Crossref requires internet connection

- No built-in PDF annotation (yet)

- No BibTeX export (planned)
