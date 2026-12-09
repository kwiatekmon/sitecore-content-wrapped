# Sitecore content wrapped

A year-end "Wrapped" for your Sitecore content team. It reads the workflow history and shows which pages changed most, who edited most, and how busy each month was.

There are two scripts:

| Script | Where it runs | What it does |
|---|---|---|
| `content-wrapped.ps1` | In Sitecore, in the PowerShell ISE of Sitecore PowerShell Extensions (SPE). XP and XM 10.x, and XM Cloud. | Reads the workflow history and lists the approved changes per page, per editor or per approval. You export the result to Excel or CSV. |
| `helpers/New-WrappedSummary.ps1` | On your own computer, in Windows PowerShell 5.1 or PowerShell 7. | Reads those exports and calculates the figures for your slides: top pages, top editors, busiest month and more. |

Both only read data. You can stop after the first step and work with the export in Excel instead.

## Quick start

1. In Sitecore, open the PowerShell ISE, paste `content-wrapped.ps1`, click **Execute**, choose a view and click **Run**. Export the list view to Excel. [Details](#step-1-the-sitecore-report)
2. On your computer, run `.\helpers\New-WrappedSummary.ps1`, pick the export in the file dialog, and open `wrapped-summary.md` in the `wrapped-output` folder. [Details](#step-2-the-summary-on-your-computer)

## Step 1: the Sitecore report

### What you need

- Sitecore PowerShell Extensions on the CM instance.
- Content editors who approve their changes in a workflow. Sitecore writes a row to the `WorkflowHistory` table for every state change. Without workflows there is no history, and this script finds nothing.
- An account that can run SPE scripts: an administrator, or a member of `sitecore\Sitecore Client Developing`.

### How to run it

#### On Sitecore XP or XM (10.x)

1. Log in to the CM: `https://<your-cm-host>/sitecore`.
2. Open the Desktop, then Sitecore start menu > **PowerShell ISE**. The Launchpad also has a PowerShell ISE tile.
3. Paste the contents of `content-wrapped.ps1` into the ISE.
4. Click **Execute** (or press Ctrl+E).
5. Fill in the dialog (see below) and click **Run**.

#### On XM Cloud (SitecoreAI)

The SitecoreAI interface (Strategy, Pages, Content Editor in the new shell) has no menu entry for PowerShell. SPE is still installed on the CM, so you open it by URL.

1. Find your environment's CM host. In **Deploy** (`https://deploy.sitecorecloud.io`), open the project and the environment. The CM host looks like `xmc-xxxx-yyyy.sitecorecloud.io`.
2. Open `https://<your-cm-host>/sitecore/shell/Applications/PowerShell/PowerShellIse` and log in if asked.
3. Paste the contents of `content-wrapped.ps1` into the ISE.
4. Click **Execute** (or press Ctrl+E).
5. Fill in the dialog and click **Run**.

If you get "access denied", your account is an editor in that organisation. Ask the organisation admin for the Admin or Developer role on the environment. Try it on a non-production environment first if you prefer, the script only reads data either way.

#### The result

The results open in a list view with a summary on top. Use the export buttons in the list view's ribbon to save the result as Excel or CSV.

One export is enough for the summary script. Run the report again with another view if you want more figures: the page view gives the top pages, the approval log gives the totals and timing, and the editor view gives more detail per editor.

#### Keep it as a report (optional)

To run it again next year without pasting, save it as a script item under `/sitecore/system/Modules/PowerShell/Script Library/<your module>/Reports`. On XP and XM it then appears under Sitecore start menu > Reporting Tools > PowerShell Reports. On XM Cloud, also add the item to your serialization in the code repository, so every environment gets it with the next deployment.

### The dialog

| Field | What it does |
|---|---|
| From, To | The date range. "To" is included. The default is 1 January of this year until today. |
| Items under (path) | Only changes to items under this path are counted. |
| Report | One row per page, one row per editor, or one row per approval. |
| Exclude users | Account names to skip, for example service accounts or yourself during setup. |
| Exclude paths | Items below these paths are skipped. Use it for content that scheduled tasks or imports update. |

The top of the script has three optional settings:

- `$homePath` and `$urlBases` add a URL column. The script builds the URL from the display names below the home item.
- `$deletionStateIds` lists workflow states that delete items, if you use a deletion workflow.

There is no language setting. The report includes every language that has approvals in the period. `$urlBases` only maps languages to URLs, for example `@{ "en" = "https://www.example.com/en" }`.

### What counts as a change

A change is one transition into a **final** workflow state, usually "Approved". Moving an item to Draft or Awaiting Approval doesn't count, and a rejected change doesn't count either. In most setups, every approved change is one new version of the item in one language.

Items deleted during the period are taken from the recycle bin (the `Archive` table), so they still appear with their original path.

### How pages and components are told apart

- **Page.** Any item with a layout (`__Renderings` or `__Final Renderings`), including a layout from standard values.
- **Component.** An item without a layout that a page uses as a rendering datasource. The script looks it up in the Links database and keeps references from layout fields in the same language. A shared component counts once for every page that uses it.
- **Items under a page.** Some items are on a page without any link to them, for example the entries of an accordion, tabs or a slider that the rendering reads as child items of its datasource. If no layout references an item, the script credits the nearest page above it in the tree. Without this, those edits would count as shared content. The cost is that an unused item left in a page's data folder also counts for that page, which is rare because nobody approves versions of items they don't use.
- **Shared content or media.** If neither applies, the item gets its own row.

### The columns

**One row per page**

| Column | Meaning |
|---|---|
| Approved changes | Page edits plus component edits. |
| Page edits | Approved versions of the page item itself. |
| Component edits | Approved versions of datasources the page uses. |
| Status | New if the page's first version was created in the period, otherwise Updated. Rows that aren't pages show Shared content, Media or Deleted. |
| Editors | Everyone who approved a change that counts for this page. |

Pages count once per language. A page in English and German appears twice.

**One row per editor**

| Column | Meaning |
|---|---|
| Approved changes | All approvals by this account. |
| Page edits, Component edits, Other | The same split as above. Other is shared content, media and deletions. |
| Pages touched | Distinct pages (per language) the editor's changes count for. |
| Busiest month, Active days | When the editor worked in Sitecore. |

**One row per approval** is the raw log, useful to check a single page.

## Step 2: the summary on your computer

The exports are raw data. `helpers/New-WrappedSummary.ps1` turns them into the numbers for your slides. It runs on your own computer, not in Sitecore, and needs no Excel and no extra modules.

### Run it

1. Download this repository (**Code** > **Download ZIP**) and unzip it, or clone it.
2. Open PowerShell in the repository folder and run:

   ```powershell
   .\helpers\New-WrappedSummary.ps1
   ```

   Or right-click the file in Explorer and choose **Run with PowerShell**.
3. The console lists the exports the script can use. A file dialog opens in your Downloads folder. Pick one or more exports (Ctrl+click for several). The script works out from the columns which export is which.
4. Answer whether to replace editor names with "Editor A", "Editor B" and so on.
5. The script prints the key figures and the top lists, writes them to a `wrapped-output` folder next to your export, and opens that folder.

If Windows blocks the script because it was downloaded, run `Unblock-File .\helpers\New-WrappedSummary.ps1`, or start it with `powershell -ExecutionPolicy Bypass -File .\helpers\New-WrappedSummary.ps1`.

### What you get

| File | Contents |
|---|---|
| `wrapped-summary.md` | All figures in one readable file, ready for your slides. |
| `key-figures.csv` | Headline numbers, for example pages changed, new pages, busiest month, latest approval. |
| `top-pages.csv`, `top-editors.csv` | The rankings. |
| `per-month.csv`, `per-weekday.csv`, `per-hour.csv` | When the work happened, ready for a chart. Needs the approval log. |

A figure that needs an export you didn't pick is left out. The script tells you which export would add it.

### Options

You can also give the files and options as parameters. Then the script asks nothing:

```powershell
.\helpers\New-WrappedSummary.ps1 -PagesFile .\pages.xlsx -LogFile .\log.csv -Anonymize
```

| Parameter | What it does |
|---|---|
| `-PagesFile`, `-EditorsFile`, `-LogFile` | The exports, .xlsx or .csv. |
| `-Anonymize` | Editor A, Editor B instead of names. A is the most active editor. |
| `-Top`, `-TopEditors` | Length of the rankings. Default 10 pages and 5 editors. |
| `-PerLanguage` | Rank each language version of a page on its own. By default the languages of a page are added up. |
| `-OutputFolder` | Where the results go. |

### Other ways

[Working with the data](docs/working-with-the-data.md) explains what you can calculate, the traps to avoid, and how to do it in Excel or with an AI assistant instead of the script.

Before you show the numbers, ask the team whether they're happy to see their names on a slide.

## Background

### Things to know

- **History starts when your database started.** If you migrated to a new instance or to XM Cloud, history usually starts on the migration date.
- **Automated changes inflate the numbers.** Scheduled tasks and imports that go through workflow count like editors. Exclude their paths or accounts.
- **Setup work counts too.** Redirects, bulk imports or a developer fixing content can make one account look like the busiest editor. Exclude those accounts if that's not what you want to show.
- **The Links database must be up to date.** If it's stale, component edits fall back to the nearest page above them or to Shared content.
- **Indirect references aren't followed.** If a teaser is only selected in another component's multilist field and not in any layout, its changes don't count for the page that shows it.
- **Dates use the server's settings.** On the XM Cloud environment we tested, dates came back in US format (month first).

### Your data stays yours

The Sitecore script only reads from the master database and changes nothing. The helper script runs on your own machine and sends nothing anywhere. If you'd like to hand the data over to an AI agent, first make sure there is no sensitive data in the export, such as editor names or paths of unpublished pages. The safest choice is the anonymised `wrapped-summary.md` instead of the raw exports. Check your company's AI policy first.

### How this was made

I wrote the scripts together with Claude Code and tested them on a real Sitecore project. That project's data isn't in this repository: all numbers in the docs are made up.

## License

MIT, see [LICENSE](LICENSE). Provided as is: test it on a non-production environment first.

Not affiliated with Sitecore or Spotify.
