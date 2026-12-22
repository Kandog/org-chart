# How the PDF bookmark change was made (v1.2.1)

Date: 2026-12-22. Commit: `b6b7276`. Release: [v1.2.1](https://github.com/Kandog/org-chart/releases/tag/v1.2.1)

This records how Claude Code analysed, planned, made, tested and released the change, and which tools it used at each step.

## Summary

| | |
|---|---|
| **Request** | Name the PDF bookmarks after each division's title, not the top manager's job title |
| **Example** | *Legal Services Division - Corporate Services Department*, not *General Manager of Corporate Services* |
| **Cause** | `render()` built each bookmark from the job title of the top box on the page |
| **Fix** | Use the existing `page_title()` text, with one bookmark per division |
| **Files changed** | `orgchart.py`, `README.md` |

## Steps at a glance

| Step | Purpose | Claude Code tool | Programs used |
|---|---|---|---|
| 1. Analyse | Find the bookmark code and the cause | Bash | `git`, `grep`, `sed`, Python |
| 2. Plan | Choose the fix | Task list (`update_plan`) | None |
| 3. Fix | Edit the code and README | Bash | Python script, `git diff` |
| 4. Test | Check every bookmark in a real PDF | Bash | Python, `reportlab`, `pypdf` |
| 5. Build | Rebuild the Windows app | PowerShell | `build_exe.bat`, PyInstaller |
| 6. Commit | Save the change in git | Bash | `git` |
| 7. Release | Push and publish | Bash, PowerShell | `git`, GitHub CLI (`gh`) |

## 1. Analyse the issue

1. Listed the project files and searched them for words such as "bookmark", "outline" and "title".
2. Found the cause in `render()` in `orgchart.py`:

   ```python
   heads = " / ".join(b.title for b in spec.groups[0])
   c.addOutlineEntry(f"{number}. {heads}", f"p{number}", level=1)
   ```

   `b.title` is the job title of the box at the top of the page.
3. Found that `page_title()` already produces the wanted text. It is what prints at the top of each page.
4. Ran a short Python script on `data/Positions_New.xlsx` to list each page's title beside its top box. This showed that many pages in a row share one division title.

That script skipped a layout setting that `render()` applies, so its page numbers differed from the real PDF. It was used only to compare titles. The page numbers were checked in step 4.

## 2. Plan the fix

| Question | Decision | Reason |
|---|---|---|
| Where does the text come from? | Reuse `page_title()` | Bookmarks always match the printed page title |
| One bookmark per page or per division? | Per division, at its first page | Per page would repeat the same title many times |
| Keep the page number prefix (`67. `)? | No | The requested example had no number |
| What about files without a Mayor? | One bookmark per division, with no entries below it | Every page of a division has the same title |

**Trade-off:** bookmarks no longer jump to a specific manager's page inside a large division.

## 3. Fix the issue

A small Python script made the replacements. It stopped if the old text was not found exactly once, and it kept each file's line endings. The result was reviewed with `git diff`.

The new code in `orgchart.py`:

```python
last_title = None
for spec in specs:
    title = page_title(spec, ch)
    if ch.root is not None and len(specs) > 1 and title != last_title:
        # the Mayor's chart: a bookmark at the first page of each division
        c.bookmarkPage(f"p{number}")
        c.addOutlineEntry(title, f"p{number}", level=1)
    last_title = title
```

The bookmark description in `README.md` was updated to match.

## 4. Test

1. Installed `pypdf` in a temporary folder, outside the project.
2. Generated a PDF from `data/Positions_New.xlsx` into the temporary folder, so the existing PDF in `output` was not touched.
3. Read the bookmarks back and checked that each division bookmark's text appears on the page it opens.

**Result:** 67 pages, and every bookmark matched its page. *Legal Services Division - Corporate Services Department* opens page 32.

## 5. Rebuild the app

`build_exe.bat` rebuilt `dist\OrgChartGenerator.exe`. The first attempt, from Bash, failed because the batch file was not found. Running it from PowerShell worked.

## 6. Commit

Committed only `orgchart.py` and `README.md` to `main`. The untracked `security-review/` folder was left out.

## 7. Push and release

1. Used `gh` to look at the earlier releases and follow the same format.
2. Started the rebuilt exe, confirmed that its window opened, then closed it.
3. Confirmed that the source files matched the commit.
4. Pushed `main` and published v1.2.1 with the exe and its SHA-256.
5. Confirmed that `main`, `origin/main` and the `v1.2.1` tag point to the same commit, and that the uploaded exe's SHA-256 matches the local file.

## Not tested

- Generating a PDF through the exe itself. Only its start-up was checked; the PDF test ran the Python code directly.
- A file without a Mayor.
- The *One PDF per division* option. Its code was not changed.
- There is no automated test suite in the project, so these checks were run by hand.
