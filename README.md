# Org Chart Generator

Turns an HR position export (Excel) into a printable org chart PDF, in the
same style as the Corporate Services org charts: one box per job, with the
title, job code, headcount and names, linked by who reports to whom.

---

## For users

### 1. Get the program

Copy **`OrgChartGenerator.exe`** to any folder on your computer (for example
`Documents\OrgChart`). You don't need to install anything, and Python isn't required.

The first time you open it, Windows may say **"Windows protected your PC"**.
Click **More info**, then **Run anyway**. (The program isn't code-signed, so
Windows doesn't recognise it yet.) It also takes a few seconds to open the
first time.

### 2. Get the data

Export the positions report from HR as an **Excel file (.xlsx)**, one sheet,
with the usual columns (see [Excel columns](#excel-columns) below). Every file
needs to have the same column layout.

Tip: put the Excel files in a folder named **`data`** next to the exe, and the
program will pick that folder automatically.

### 3. Make the chart

1. Double-click **OrgChartGenerator.exe**.
2. **Source data**: click **File(s)...** to choose one or more Excel files, or
   **Folder...** to use every Excel file in a folder. The line underneath
   shows which files were found.
3. **Destination folder**: click **Folder...** to choose where the PDFs go.
   Click **Open** to view that folder.
4. Change any options (see below), then click **Generate Org Chart**.
5. The messages at the bottom show each file as it's made, and the PDF opens
   when it's finished.

A file with the **Mayor** (Position ID `12007`, Job Code `MA01`, Job Title
*Mayor*) makes one chart for the whole organization that always starts at the
Mayor: everyone who reports to the Mayor, then everyone who reports to them,
and so on. If position `12007` isn't in the file, the first row with Job Code
`MA01` (or else Job Title *Mayor*) is used. A position whose *Reports To
Position ID* is blank or not in the file is drawn after the Mayor's chart.

A file without a Mayor (like `TIS.xlsx`) gets a chart per **Division Name**
instead, with its own title and totals. Rows with a blank Division Name are
charted by their Department Name.

With **PDF output** set to *All divisions in one PDF* (the default), each
Excel file becomes one PDF named `<file name>_orgchart.pdf`, for example
`Positions_New.xlsx` becomes `Positions_New_orgchart.pdf`. The PDF's
bookmarks list each division by its page title (for example *Legal Services
Division - Corporate Services Department*) and jump to its first page. In a
file without a Mayor, the divisions follow each other, sorted by the full
Division Name (so `CAO-...` comes before `COR-...`). With *One PDF per division*, each division becomes its own PDF in a
folder named `<file name>_orgchart`, for example
`Positions_count_orgchart\COR-Technology Innovation and Services Division.pdf`.
Making it again replaces the old PDFs.

The program remembers your folders and options for next time.

### Options

| Option | What it does |
|---|---|
| **Page size** | Tabloid 11 x 17 (default), Legal or Letter, all landscape. **Auto** makes one large page that fits the whole chart, which is good for viewing on screen. |
| **Split wide charts across pages** | If the chart is too big to read on one page, it's split into as many pages as needed, so text is never shrunk below 80%. A branch that doesn't fit is shown as its manager's box with **See page N**, and that branch continues on its own page(s). The line under the date shows where a page sits in the organization (for example *Mayor › Chief Administrative Officer*) and which page it continues from. A box with more than 40 names lists them in several columns. Turn it off to squeeze everything onto one page. |
| **PDF output** | *All divisions in one PDF*, or *One PDF per division* (see above). |
| **"Updated" date** | The date printed under the title. Defaults to today. |
| **Approved Core Complement** | Not shown by default. Tick **Show** to add the box at the top right. Leave the number blank to count it from the data (see below), or type the approved number. A typed number is only used when the file makes one chart. |
| **Logo** | Untick **Show logo** for no logo. Leave the path blank for the Kitchener logo, or click **Image...** to use a different picture. |
| **Open the PDF when finished** | Opens the PDFs once they are made (the first 5, if you make many at once). |

### Reading the chart

- **Lines** go from each position to the position in its *Reports To
  Position ID*.
- **Each box** is one *Job Code* reporting to one position. Rows with the
  same Job Code and the same *Reports To Position ID* share a box; the same
  Job Code under a different position is a separate box.
  A position that has people reporting to it gets a box of its own, even if
  others under the same position have the same Job Code (for example, three
  *Deputy Fire Chief* boxes, each with its own team below).
  - Job Title
  - `(Job Code)` followed by the number of rows (seats) in the box
  - One line per row: the employee's legal first and last name, or
    **VACANT** if both *Legal First Name* and *Legal Last Name* are empty
- **Double border**: the position has people reporting to it.
- **Dashed border**: a temporary position or employee. Temporary positions
  get their own box, separate from the permanent positions with the same job code.
- **Centred**: the top box of every page sits in the middle of the page, and
  each box is centred over the people who report to it.
- **Interim/Acting positions** are shown right beside the permanent
  position they cover (for example *Interim Manager of Systems Architecture
  and Development* next to *Manager of Systems Architecture and
  Development*). Each keeps its own staff underneath it, so nobody is drawn
  as reporting to both.
- **Grey box at the top** (only in a chart per division): the position this
  division reports to, which is outside the division (for example the
  General Manager), with its *Manager Name*.
- **People with no Position ID** (for example co-op students) are still
  shown, in the box for their Job Code under the position they report to.
- **Title**: the Division Name and Department Name without their prefix, for
  example *COR-Technology Innovation and Services Division* and
  *COR-Corporate Services Department* become *Technology Innovation and
  Services Division - Corporate Services Department*. On the Mayor's chart,
  which covers many divisions, each page is titled from the Division and
  Department most of the people on that page are in.
- **Top-right box**: the number of positions, employees and vacancies in
  the chart, plus *Approved Core Complement* above it if you turned it on.

#### Codes after names

| Code | Meaning | How it's decided |
|---|---|---|
| `l` | on leave | *Employment Status* is "Unpaid Leave" or "Paid Leave" (for example *Scott Simpson(l)*) |
| `tt####` | temporary transfer **to** job #### | the same person (same *Person ID External*) is also in a temporary position; shown on their home position |
| `ttf####` | temporary transfer **from** job #### | shown on the temporary position, pointing back to their home job |
| `PT` | part-time | *Position_Employment Type* says "Part Time", or *FTE* is less than 1 |

The code is written right after the name, for example *Scott Simpson(l)* or
*Jane Doe(l, PT)*. The legend on the chart lists only `PT`; the `l` and
`tt`/`ttf` codes still appear on names but aren't listed in the legend.

The HR export doesn't always contain this information. To add a code by
hand, add a column called **`Org Chart Code`** to the Excel file and type
the code on that person's row (for example `l`, `ttf0502`, or `l, PT`).

#### Approved Core Complement

If you leave it blank, it's the number of **different Position IDs in the
division whose *Position_Employment Type* starts with "Regular"**. Temporary and student
positions aren't counted, and a position shared by two people counts once.
If the file has no *Position_Employment Type* column, every Position ID counts.
If the approved number is different, type it in the option box.

### Excel columns

The first sheet is used, and the first row must be the column headings.

**Required** (spelled exactly like this):

| Column | Used for |
|---|---|
| Position ID | Unique ID of the position |
| Reports To Position ID | The *Position ID* this position reports to. Draws the lines, and splits a Job Code into separate boxes when they report to different positions. |
| Job Code | Groups rows into one box; shown under the title (as 4 digits, e.g. `0050`) |
| Job Title (or Position Title) | The box title. *Position Title* is used if there is no Job Title. |
| Legal First Name, Legal Last Name | Names in the box. **Both empty means VACANT.** |

**Optional** (used if present):

| Column | Used for |
|---|---|
| Division Name, Department Name | One chart per division; chart title (a prefix such as `COR-` is removed) |
| Manager Name | Name in the grey top box (chart per division) |
| Person ID External | Finds people in two positions (`tt`/`ttf` codes) and counts each employee once |
| Position_Employment Type | Temporary (dashed box), Regular (complement), Part Time (`PT`) |
| Employment Status | On leave (`l`) |
| FTE | Part-time (`PT`) if less than 1 |
| Org Chart Code | Codes typed in by hand |

Other columns are ignored.

### Troubleshooting

| Problem | What to do |
|---|---|
| "Windows protected your PC" | Click **More info**, then **Run anyway**. |
| `ERROR ...: missing columns [...]` | The Excel headings don't match. Check the spelling of the required columns above. |
| `ERROR` mentioning *Permission denied* | The PDF is open in a PDF viewer. Close it and generate again. |
| "No Excel files (.xlsx) in this folder" | The folder has no `.xlsx` files. Old `.xls` files aren't supported; open them in Excel and use **Save As** with *Excel Workbook (.xlsx)*. |
| A box is in the wrong place | Check *Reports To Position ID* for that row in Excel: it must be the *Position ID* of the position it reports to. |
| A person is missing or shows VACANT | Check that *Legal First Name* or *Legal Last Name* is filled in for that row. |
| Interim box isn't beside the real position | The two must report to the same position, and the titles must match apart from the word "Interim"/"Acting", "of", commas and text in brackets. |

### Running without the window

The exe can also run without the window, for scheduled jobs. Give it
arguments and it makes the PDFs without opening a window (it doesn't print
any messages, so check the output folder):

```powershell
.\OrgChartGenerator.exe --data "C:\HR\exports" --out "C:\OrgCharts" --page letter
```

| Argument | Meaning |
|---|---|
| `FILE ...` | One or more Excel files (instead of `--data`) |
| `--data FOLDER` | Use every Excel file in this folder (default: `data` next to the exe) |
| `--out FOLDER` | Where to write the PDFs (default: `output` next to the exe) |
| `--page tabloid\|legal\|letter\|auto` | Page size (default `tabloid`) |
| `--no-split` | Keep each division on one page |
| `--pdf one\|per-division` | All divisions in one PDF (default), or a PDF per division |
| `--date "October 20, 2025"` | Text after "Updated" |
| `--show-complement` | Show the Approved Core Complement box (not shown by default) |
| `--complement 63` | With `--show-complement`: the number to show (only for a file that makes one chart) |
| `--logo PATH` / `--logo ""` | Different logo / no logo |

---

## For maintainers

### Files

| File | Purpose |
|---|---|
| `orgchart.py` | Reads Excel, builds the tree, lays out and draws the PDF. Also a command-line tool. |
| `orgchart_gui.py` | The window (Tkinter). Calls `orgchart.generate()`. |
| `OrgChart.bat` | Opens the window using the project's Python (no exe needed). |
| `build_exe.bat` | Builds `dist\OrgChartGenerator.exe` with PyInstaller. |
| `assets\kitchener_logo.png`, `assets\orgchart.ico` | Logo and app icon (bundled into the exe). |
| `requirements.txt` | Python packages: `openpyxl`, `reportlab`. |

### Run from source

```powershell
python -m venv .venv
```
```powershell
.venv\Scripts\python -m pip install -r requirements.txt
```
```powershell
.venv\Scripts\python orgchart.py
```
```powershell
.venv\Scripts\pythonw orgchart_gui.py
```

`orgchart.py` takes the same arguments as the exe (see above).

### Build the exe

```powershell
.\build_exe.bat
```

This writes `dist\OrgChartGenerator.exe` and copies this README next to it.
Give users those two files. Rebuild
after any change to `orgchart.py`, `orgchart_gui.py` or the assets.

When run from the exe, settings are saved per user in
`%APPDATA%\OrgChartGenerator\settings.json`. When run from source, they're saved in
`orgchart_gui_settings.json` next to the script.

### Changing the look

Sizes, fonts and spacing are constants near the top of `orgchart.py`
(`BOX_W`, `FONT_SIZE`, `H_GAP`, `V_GAP`, ...). `MIN_SCALE` is the smallest the chart may be shrunk before it's split into more pages, and `MAX_NAME_ROWS` is how many names a box lists before it starts another column. The legend text is in
`LEGEND_CODES`. Column names are the `COL_*` constants. If HR renames a
column, change it there.
