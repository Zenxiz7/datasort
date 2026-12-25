# DataSort — Smart Document & Data Organizer

A lightweight, 100% browser-based web app for sorting, categorizing, cleaning, and exporting messy spreadsheets and documents without uploading data to a server.

## Features
- **Multi-Format Drop Zone:** Supports `.csv`, `.xlsx`, `.xls`, `.pdf`, `.docx`, `.txt`, and `.json` with automatic file categorization.
- **Custom Pre-Clean Categorizer:** Type your own category names, target columns, conditions (`contains`, `excludes`, `>`, `<`, `=`), and keywords before cleaning, with live match counts.
- **Data Cleaning & Audit:** Deduplication, whitespace cleanup, casing fixes, invalid email / missing field flagging, interactive charts, and CSV / Excel (`.xlsx`) export.
- **Light & Dark Themes:** Clean Light default with a Dark Mode toggle.

## Run Locally
Open `index.html` directly in your browser, or run a local dev server:

```powershell
python -m http.server 8000
```
Then open `http://localhost:8000`.
