# Ross Gequilapo — Tech & Ops VA Portfolio + DataSort VA

An all-in-one Virtual Assistant portfolio website with a live, 100% browser-based **Smart Document & Data Organizer** (`DataSort VA`).

## Features
- **Universal Multi-File Drop Zone:** Supports `.csv`, `.xlsx`, `.xls`, `.pdf`, `.docx`, `.txt`, and `.json` — automatically parses and categorizes each file locally in the browser.
- **Pre-Clean Custom Categorizer:** Type your own category names, target columns, conditions (`contains`, `excludes`, `>`, `<`, `=`), and keywords *before* cleaning, with live match counts and quick presets.
- **Data Cleaning & Quality Audit:** Deduplication, whitespace cleanup, casing standardization, email/missing-field validation, interactive Chart.js dashboards, and CSV / Excel (`.xlsx`) / Client Report exports.
- **Clean Light Default + Dark Mode Toggle:** Matches your resume palette and saves user preference.

## Preview Locally
Simply double-click `index.html` to open it in your browser, or run a local server:

```powershell
python -m http.server 8000
```
Then open `http://localhost:8000`.

## Publish Online for Free (For Your VA Resume Link)
### Option 1: Netlify Drop (Fastest — 30 seconds)
1. Go to [app.netlify.com/drop](https://app.netlify.com/drop).
2. Drag and drop this entire `ross-va-portfolio` folder onto the page.
3. You immediately get a live `https://...netlify.app` link to put on your resume, Upwork, OnlineJobs.ph, and LinkedIn.

### Option 2: GitHub Pages (Best for Resume)
1. Create a public GitHub repository (e.g., `ross-va-portfolio`).
2. Upload `index.html`, `styles.css`, `app.js`, and `README.md`.
3. Go to **Settings → Pages → Source: Deploy from a branch (`main` / `root`)**.
4. Your site will be live at `https://<your-username>.github.io/ross-va-portfolio/`.
