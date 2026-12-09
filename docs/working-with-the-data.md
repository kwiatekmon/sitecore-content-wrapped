# Working with the data

The Sitecore report gives you raw data. A list of 2,000 pages in Excel isn't a Wrapped yet, so this guide shows how to turn the exports into the handful of numbers people remember: the top pages, the busiest editors, the busiest month.

## 1. Export the reports you need

Run `content-wrapped.ps1` once per report type you want, with the same dates and root path each time. In the list view, click the **CSV** or **Excel** export button in the ribbon. Excel (.xlsx) and CSV both work, and the file names don't matter.

One export is enough to start. Each one adds figures:

| Report | Gives you |
|---|---|
| One row per page | Top pages, pages changed, new pages, pages per language |
| One row per approval | Totals, busiest month, weekday and hour, latest approval, top editors |
| One row per editor | Top editors with page and component edits, pages touched and active days |

For a "top pages" story, export the page view. For a "when and who" story, export the approval log. The editor view adds detail to the editor ranking.

The reports have no language setting. They include every language that has approvals in the period. To look at one language only, filter the Language column in Excel and save the file before you go on.

## 2. What you can calculate

| Question | Export | How |
|---|---|---|
| How many changes did we approve? | approval log | Count the rows. |
| Which pages changed most? | pages | Sort by Approved changes. Add up the languages of one page by Path. |
| Which page was edited most by itself? | pages | Sort by Page edits. |
| Where did the work happen, on pages or in components? | approval log | Count the rows per Change value. |
| How many pages went live? | pages | Count rows with Status New. Count distinct paths to ignore languages. |
| Who edited most? | editors | Sort by Approved changes. |
| Who looked after the most pages? | editors | Sort by Pages touched. |
| What was the busiest month, weekday or hour? | approval log | Group by the Date column. |
| Who approved latest at night or on a weekend? | approval log | Sort by the time of day, or filter Saturday and Sunday. |
| How many items did we delete? | approval log | Count rows with Change Deleted. |

## 3. Watch out for these traps

- **Don't add up "Approved changes" from the pages export to get a total.** A component used on five pages appears on all five rows. The approval log counts every approval once, so take the total from there.
- **Pages appear once per language.** "Home" in German and in French are two rows. Group by Path to rank pages, not language versions.
- **Exclude what isn't editorial work.** Service accounts, imports and your own setup work belong in the "Exclude users" and "Exclude paths" fields of the report, before you export.
- **Anonymise before you share outside the team.** Rankings of named people on a slide can be sensitive. Ask the editors first, or use "Editor A", "Editor B".

## 4. Option A: the helper script

`helpers/New-WrappedSummary.ps1` reads the exports and calculates everything in the table above. It runs on your own machine, not in Sitecore, in Windows PowerShell 5.1 or PowerShell 7. You don't need to edit the script.

The easiest way is to start it without parameters, or right-click it and choose **Run with PowerShell**:

```powershell
.\helpers\New-WrappedSummary.ps1
```

The console first lists the three exports it can use. Then a file dialog opens. Pick one, two or all three files at once (Ctrl+click). The script works out from the columns which export is which, so the file names don't matter. It then asks whether to anonymise the editor names. It writes the results to a `wrapped-output` folder next to the first file you picked and opens that folder at the end. On Linux or macOS, where there's no file dialog, it asks for the paths in the console.

To run it without questions, for example a second time with the same files, give the files as parameters:

```powershell
.\helpers\New-WrappedSummary.ps1 `
    -PagesFile .\pages.csv `
    -EditorsFile .\editors.csv `
    -LogFile .\log.csv `
    -Anonymize
```

Every file is optional, but you need at least one. The more you give it, the more it calculates. Without the approval log there are no totals and no timing.

| Parameter | What it does |
|---|---|
| `-PagesFile`, `-EditorsFile`, `-LogFile` | The exports, as .csv (comma, semicolon or tab) or .xlsx. |
| `-OutputFolder` | Where the results go. Default `.\wrapped-output`, or next to the first picked file when the dialogs ask for the files. |
| `-Top` | How many pages to rank. Default 10. |
| `-TopEditors` | How many editors to rank. Default 5. |
| `-PerLanguage` | Rank each language version separately instead of adding the languages up. |
| `-Anonymize` | Replace names with "Editor A", "Editor B" and so on. A is the most active editor. |

It writes these files into the output folder:

| File | Contents |
|---|---|
| `key-figures.csv` | Headline numbers: total changes, page and component edits, pages changed, new pages, pages per language, busiest month, day and weekday, latest and earliest approval, weekend approvals, most active editor. |
| `top-pages.csv` | The top pages with languages, page edits and component edits. |
| `top-editors.csv` | The top editors. |
| `per-month.csv`, `per-weekday.csv`, `per-hour.csv` | When the work happened, ready for a bar chart. |
| `wrapped-summary.md` | All of the above in one readable file. |
| `wrapped.xlsx` | All tables as sheets, if the ImportExcel module is installed. |

The script reads .xlsx files itself, without Excel or extra modules, also while the file is open in Excel. Only the optional `wrapped.xlsx` output needs the free ImportExcel module (Apache 2.0 license). Install it once if you want that file:

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

If Windows blocks the script because it was downloaded, run `Unblock-File .\helpers\New-WrappedSummary.ps1` first. If it still refuses to run, start it with `powershell -ExecutionPolicy Bypass -File .\helpers\New-WrappedSummary.ps1`.

## 5. Option B: Excel only

Open the exports in Excel and use:

- **Sort** for the top pages and top editors (Data > Sort, by Approved changes, largest first).
- **A PivotTable** on the approval log for changes per month: put Date in Rows, group it by Months, and put Change in Values as Count.
- **COUNTIF** for single numbers, for example `=COUNTIF(C:C,"New")` on the pages export for new pages.
- In Microsoft 365, `=TAKE(SORTBY(A2:K5000,D2:D5000,-1),10)` returns the top 10 rows sorted by column D.

## 6. Option C: an AI assistant

If you'd like to hand the data over to an AI agent, first make sure there is no sensitive data in the export. Editor names, page paths of unpublished pages and work times can all be personal or confidential. Remove or anonymise those columns, or use the anonymised `wrapped-summary.md` instead, and follow your company's AI policy.

You can attach the exports to an AI assistant and ask for the figures. That's quick, but language models sometimes miscount large tables. Ask it to show how it calculated each number, and compare the totals with `key-figures.csv` or with Excel before you publish anything.

A good shortcut is to give the assistant `wrapped-summary.md` instead of the raw exports. The numbers in it are already calculated, so the assistant only has to design the slides.

## 7. From numbers to slides

Pick three or four numbers, not twenty. These usually work best:

1. the total number of approved changes, as one big number;
2. the top 10 pages;
3. the top 5 editors (anonymised if the slides leave the team);
4. the busiest month, or the latest approval at night, for a smile.

Build the slides in PowerPoint, Canva or Figma, or generate backgrounds with an image AI and add the exact numbers on top. Image generators often misspell numbers, so don't let them write the figures.
