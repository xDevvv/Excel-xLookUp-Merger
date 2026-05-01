# Excel Diff Merger — Safe Live File Updater

A browser-based tool for comparing and merging Excel files **without ever overwriting your original data**.

This app lets you safely inspect differences between two spreadsheets and decide how to apply updates — all fully client-side.

---

## ✨ Features

- 🔒 **Safe Mode (Non-destructive)**
  - Your original Excel A file is never modified
  - All processing happens in your browser

- 🔍 **Diff Analysis**
  - Compare Excel A (current file) vs Excel B (new values)
  - See exactly which cells will change

- 🔗 **Column Mapping**
  - Map columns from Excel B → Excel A
  - Flexible matching using a key column (like `XLOOKUP`)

- 📊 **Detailed Diff Report**
  - Changed cells
  - Unchanged cells
  - Missing matches

- 📥 **Download Options**
  - Diff report (for manual updates)
  - Fully merged Excel copy (safe replacement)

---

## 🚀 How It Works

### 1. Upload Files
- **Excel A** → your current/live file  
- **Excel B** → file with updated values  

### 2. Configure
- Select sheets for both files
- Choose key columns (used for matching rows)

### 3. Map Columns
- Define which columns from B update A

### 4. Run Diff
- The app compares values and shows:
  - Changed cells
  - Unchanged cells
  - Missing matches

### 5. Download
- Export a **diff report** or a **merged copy**

---

## 🛡️ Safety Design

- ✅ 100% client-side (no uploads to servers)
- ✅ Original file is never overwritten
- ✅ You control when and how updates are applied
- ✅ Ideal for shared/team Excel environments

---

## 🧠 Use Cases

- Updating master spreadsheets safely
- Reconciling data from multiple sources
- Auditing changes before applying updates
- Replacing risky `VLOOKUP/XLOOKUP` workflows

---

## 🏗️ Tech Stack

- Vanilla JavaScript
- [SheetJS (xlsx)](https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js)
- HTML + CSS (no frameworks)

---

## ⚡ Performance Notes

- Processes large files in chunks
- UI rendering is capped (500 rows) for speed
- Full data is always included in downloads

---

## 📁 Output Files

### Diff Report
Contains:
- Cell-level changes
- No-match rows
- Summary sheet

### Merged Copy
- A fully updated version of Excel A
- Safe to replace manually when ready

---

## ⚠️ Best Practices

- Always review the diff before applying changes
- Keep a backup of your original file
- Ensure key columns are clean (no duplicates or formatting issues)

---

## 🔮 Possible Improvements

- Row-level diff grouping
- Highlight only changed rows
- Duplicate key detection
- Smart auto-mapping of columns

---

## 📄 License

MIT — free to use and modify.

---

## 🙌 Acknowledgements

- SheetJS for Excel parsing
- Inspiration from real-world Excel workflow pain 😄