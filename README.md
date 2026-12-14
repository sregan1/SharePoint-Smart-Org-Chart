# Smart Org Chart — Employee Directory & Org Chart

[![Website](https://img.shields.io/badge/Website-sharepointsmartsolutions.com-blue)](https://sharepointsmartsolutions.com/smart-org-chart) [![User Guide](https://img.shields.io/badge/User%20Guide-Read%20Now-green)](USER-GUIDE.md) [![Download](https://img.shields.io/badge/Download-Latest%20Release-CA5010?logo=github&logoColor=white)](../../releases/latest) [![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

A SharePoint Framework web part that gives any SharePoint Online page a searchable **Employee Directory** and an interactive **Org Chart**, both powered live from Microsoft Graph.

![SPFx](https://img.shields.io/badge/SPFx-1.18.2-0078D4?logo=microsoft&logoColor=white) ![React](https://img.shields.io/badge/React-17.0.1-61DAFB?logo=react&logoColor=black) ![TypeScript](https://img.shields.io/badge/TypeScript-4.7.4-3178C6?logo=typescript&logoColor=white) ![Fluent UI](https://img.shields.io/badge/Fluent%20UI-8.x-0078D4?logo=microsoft&logoColor=white)

![Smart Org Chart overview showing an interactive org chart tree spanning several levels of the organization](docs/screenshots/01-overview.png)

---

## Features

### Employee Directory

| Feature | Detail |
|---|---|
| **Card grid** | Responsive grid showing photo, name, job title, department, office, email, and phone |
| **List view** | Compact single-row list alternative to the card grid |
| **Real-time search** | Filters by name, title, email, department, office, phone, or any field shown on the cards as you type |
| **A–Z filter** | Alphabet bar with a First Name / Last Name switch at its right end; Last Name also sorts the list by last name; your choice is remembered |
| **Sortable list columns** | Click a list-view column heading to sort ascending, descending, or back to the default order |
| **Your own list columns** | A **Columns** button in list view lets each reader hide, show and reorder the columns (name and chat stay put); saved per reader in the browser, with Reset to default |
| **Department & office filters** | Dropdown filters appear automatically whenever more than one distinct value exists; an admin can hide either one |
| **Multi-select filters** | The department filter takes several values at once; fields marked **Filter by this field** get their own multi-select filter |
| **Contact actions** | The **⋯** menu on each card/row: call in Teams, schedule a Teams meeting, download a vCard, open the Microsoft 365 profile |
| **Shareable links** | Search, letter, filters, and page live in the page URL, so a filtered view can be bookmarked or shared (assumes one Directory per page) |
| **Pagination** | Configurable cards-per-page (10–200) |
| **Export to CSV** | Downloads the current filtered list as an Excel-compatible CSV file |

### Org Chart

| Feature | Detail |
|---|---|
| **Three layouts** | Org Chart, Drill-Down, and Left to Right |
| **Lazy expand** | Branches fetched from Graph on demand when expanded |
| **Expand All** | Loads and expands the full organization from Microsoft Graph in one click |
| **Total & direct headcount** | Every card shows direct reports and, when larger, the total headcount below that person at every level |
| **Keyboard navigation** | Arrow keys and Home/End move between cards in the tree layouts; the search dropdown supports arrow keys and Enter |
| **View from person** | Re-root the chart at any person without changing the admin configuration |
| **Department filter** | Narrow the chart to one or more departments |
| **User type filter** | Show or hide members and guest users independently |
| **Statistics panel** | Headcount, members, guests, and departments overlaid on the chart |
| **Map-like navigation** | Drag to pan and mouse-wheel zoom around the pointer on the tree layouts; zoom 1%–150% (type any percentage), **Fit entire chart**. Opens fitted, or — for a large organization — at a readable 60% looking at the root instead of an unreadable overview; each layout remembers where you left it. On touch devices, **Explore chart** mode adds one-finger pan and pinch zoom without trapping page scrolling. Cards render once, so large organizations stay responsive |
| **Export to PDF** | Choose **Download as PDF** from the toolbar's Download menu to open the print dialog for the chart (choose **Save as PDF**); allow pop-ups for the site if nothing opens |
| **Export to CSV** | CSV button in the toolbar downloads the currently visible chart data |
| **Export to PNG / SVG** | Choose PNG or SVG from the toolbar's Download menu to download the visible tree as a picture (initials instead of photos; very large charts are scaled down for PNG) |
| **Minimap** | When the chart is larger than the view, a small overview appears in the corner — click or drag it to move around |
| **Fields on cards** | Fields marked **Show on chart cards** appear as extra lines on each card (first three) |

### People Cards & Presence

| Feature | Detail |
|---|---|
| **Profile photos** | Loaded from Microsoft Graph with base64 caching; initials avatar as fallback |
| **Presence badges** | Live availability from Microsoft Teams, refreshed every 60 seconds |
| **Person profile card** | Full card with manager chain, dotted-line relationships, custom attributes, headcount, and action buttons (Chat, Email, Focus) |
| **Additional Card Fields** | Admin-configured fields — built-in (manager, mobile, …) or Entra ID (Employee ID, Cost Center, etc.) — up to 20, orderable; choose per field whether it shows on Directory cards/columns, the profile card, org chart tree cards (up to 3), and as a Directory filter; standard fields (email, phone, department, office) can be added to the list to reorder them, and the profile card can have its own order |
| **External People** | Contractors, partners, and vacancies who are not in Microsoft 365, added inline or read from a CSV file, placed under their manager (directory user or another external person) |

### Admin & Personalization

| Feature | Detail |
|---|---|
| **User account filters** | Hide disabled accounts, guests, accounts without a job title or department; exclude by name/email pattern; restrict to tenant domain — reports of a hidden manager are re-linked to the next visible manager, so hiding an account never orphans part of the org chart |
| **Themes** | Modern, Minimal, Corporate, Dark, and Custom (pick your own accent color, with a built-in contrast check — applied to cards, the chart, and the header bar) |
| **Configurable data source** | Graph API (real-time), SharePoint Search (legacy), or Auto (Graph with SP Search fallback) |
| **Local data caching** | User/org data is cached locally for up to 4 hours; a header-bar **Refresh data** button forces an immediate reload |
| **User preferences** | Per-user card size, font size, visible fields (including each configured custom field), compact mode, and Reset to Defaults — saved to `localStorage` |
| **Configurable zoom & font size** | Admin sets defaults; users can override font size in their own preferences |
| **Customizable view labels** | Admin can rename the "Employee Directory" and "Org Chart" labels shown in the header bar |
| **30 languages** | Interface automatically follows each user's Microsoft 365 display-language setting — see [Localization](#localization) |
| **Demo mode** | Built-in mock data (150 / 500 / 1,000 people) — no Graph permissions needed; auto-fills Top-Level User with the sample CEO if it's empty (a saved real user is ignored while demo is on, not lost) |

![Employee Directory card grid view](docs/screenshots/03-directory-overview.png)

---

## Screenshots

| | |
|---|---|
| **Employee Directory** | **Org Chart — Drill-Down** |
| ![Employee Directory card grid](docs/screenshots/03-directory-overview.png) | ![Org Chart drill-down view](docs/screenshots/06-orgchart-drill.png) |
| **Org Chart tree** | **Person profile card** |
| ![Org Chart tree layout](docs/screenshots/08-orgchart-vertical.png) | ![Person profile card with presence and action buttons](docs/screenshots/12-person-card.png) |
| **Department filter** | **Custom theme** |
| ![Department filter dropdown](docs/screenshots/11-orgchart-deptfilter.png) | ![Custom theme org chart](docs/screenshots/15-theme-custom.png) |

See the **[User Guide](USER-GUIDE.md)** for the full screenshot tour and feature walkthroughs.

---

## Installation (No Build Required)

1. Download `smart-org-chart.sppkg` from the [latest release](../../releases/latest).
2. Go to **SharePoint Admin Center** → **More features** → **Apps** → **App Catalog**.
3. Upload `smart-org-chart.sppkg`. Check **Make this solution available to all sites** for tenant-wide deployment, then click **Deploy**.
4. Go to **Advanced** → **API access** and approve both pending Graph permissions:
   - `Microsoft Graph — User.Read.All`
   - `Microsoft Graph — Presence.Read.All`
5. Edit any SharePoint page, click **+**, search for **Smart Org Chart**, and add it.
6. Open the property pane and set **Top-Level User** to the UPN or email of your org root (e.g. `ceo@company.com`).

> Without the Graph API permissions approved in step 4, the web part loads but cannot retrieve user data or presence status.

---

## Prerequisites (for Development Only)

| Requirement | Detail |
|---|---|
| **Node.js** | 18.x LTS — SPFx 1.18 is not compatible with Node 20+ |
| **SharePoint** | Online (Microsoft 365) |
| **SPFx** | 1.18.2 |
| **Permissions to deploy** | Site Owner or above |

---

## Development Setup

```bash
git clone https://github.com/sregan1/SharePoint-Smart-Org-Chart.git
cd SharePointSmartOrgChart
npm install
```

Open `config/serve.json` and replace the placeholder with your SharePoint site URL:

```json
{
  "initialPage": "https://YOURTENANT.sharepoint.com/sites/YOURSITE/_layouts/workbench.aspx"
}
```

Then start the local development server:

```bash
gulp serve
```

To run the demo mode locally without a SharePoint tenant:

```bash
npm run demo:screenshots
```

This builds a standalone webpack bundle, starts a local HTTP server, and captures screenshots via Puppeteer. Output goes to `docs/screenshots/`. You can also run the demo server manually — see the `demo/` folder.

---

## Build & Deploy

```bash
npm run ship
```

Cleans prior artifacts, bundles in production mode, and produces `sharepoint/solution/smart-org-chart.sppkg`. (`npm run package` is an equivalent alias that skips the clean step.)

**Deploy to SharePoint:**

1. Go to **SharePoint Admin Center** → **More features** → **Apps** → **App Catalog**.
2. Upload `sharepoint/solution/smart-org-chart.sppkg`.
3. Check **Make this solution available to all sites**, then click **Deploy**.
4. Approve Graph permissions under **Advanced** → **API access** (see [Graph API Permissions](#graph-api-permissions)).

### Automated tests

Puppeteer suites drive the standalone demo harness (no SharePoint needed) and require Google Chrome (set `CHROME_PATH` if it is not at the default Windows location): external people, tree navigation, features, Directory, Org Chart and the Custom Attributes property pane. Plain Node suites cover the service and utility logic (`units`), the web part host (`webpart`) and the locale files (`locales`: parse, key parity, no English leftovers). `npm test` builds the demo once and runs all ten suites in parallel; `npm run test:serial` runs them one at a time.

```bash
npm run test:navigation       # map-like pan/zoom on 150/500/1,000-person trees, touch, property pane
npm run test:external-people  # CSV + inline External People, collapsed rows, external managers, warnings
npm run test:features         # Directory filters, URL state, contact actions, PNG/SVG export, minimap, card fields
npm run test:units            # Node-only: units, web part host, locale files (no build or Chrome needed)
npm run test:external-csv     # CSV reader: parsing, delimiters, encodings, URLs, errors
```

---

## Configuration

All settings below are configured in the web part property pane (edit the page → click the web part → pencil icon). They apply to everyone viewing that page, and most take effect immediately — no page reload required. **General** and **Visual Style** are open by default; every other group is collapsed until you expand it. Group headings in the sections below may not match the pane exactly — Top-Level User and Data Source are in **General**, and Default Zoom is in **Visual Style**.

### General

| Setting | Default | Description |
|---|---|---|
| **Default View** | Directory | Which view opens first — Employee Directory or Org Chart |

### Branding

| Setting | Default | Description |
|---|---|---|
| **App Title** | _(empty)_ | Text shown in the header bar alongside the current view name |
| **Logo URL** | _(empty)_ | Full URL to a PNG/SVG/JPG logo (e.g. `https://contoso.sharepoint.com/sites/mysite/SiteAssets/logo.png`) |
| **Employee Directory View Label** | _(empty)_ | Overrides the "Employee Directory" name shown in the header bar; blank uses the default (localized) name; type `[blank]` to hide the label entirely |
| **Org Chart View Label** | _(empty)_ | Overrides the "Org Chart" name shown in the header bar; blank uses the default (localized) name; type `[blank]` to hide the label entirely |

### Visual Style

| Setting | Default | Description |
|---|---|---|
| **Chart Theme** | Modern | Modern, Minimal, Corporate, Dark, or Custom (pick your own accent color via a color picker, with a live contrast check) |
| **Default Font Size** | 100% | Starting text scale for all users (75%–175%); users can override in preferences |
| **Default Org Chart Layout** | Org Chart | Org Chart, Drill-Down, or Left to Right |

### Data Source

| Setting | Default | Description |
|---|---|---|
| **Data Source** | Auto | Auto (Graph with SP Search fallback), Graph API, or SharePoint Search |

> Graph API is strongly recommended. New users and manager changes appear immediately — no indexing delay.
>
> User/org data is cached locally for up to 4 hours to avoid re-downloading the whole directory on every page load. Use the **Refresh data** button in the header bar to force an immediate reload.

### Custom Attributes

Surface up to 10 additional Entra ID fields on Directory cards/columns and the Org Chart profile card — e.g. `employeeId`, `companyName`, `city`, or an on-premises AD extension attribute (`extensionAttribute1`–`extensionAttribute15`) for things like cost center or building. Each entry has a display label and independent "Show in Directory" / "Show in Org Chart" toggles. Requires the Graph API or Auto data source.

Pick each field from the **Field** dropdown, which groups them as *Built-in fields*, *Entra ID attributes*, and *Extension attributes*. Picking a field fills in a default display label that you can change. Use the ▲ / ▼ buttons on each row to set the order — Directory cards, list columns, and the profile card show the fields in that order. Up to 20 fields can be configured. Each row also has **Filter by this field** (adds a Directory filter) and **Show on chart cards** (adds a line to org chart cards).

The built-in fields work with every data source and need no extra fetching:

| Field | Shows |
|---|---|
| Manager | The person's manager (display name) |
| Mobile | Mobile number only, as a tap-to-call link |
| Business phone | Business phone only, as a tap-to-call link |
| Department, Office | As stored on the user |
| Email | As a mailto link |
| Username | The user principal name |
| Direct reports | Number of direct reports (hidden when 0) |

Built-in fields appear on Directory cards and list columns. The standard fields (Department, Office, Email, business and mobile phone) otherwise have a fixed spot; **+ Add standard fields** puts them in this list so they can be reordered, relabeled or hidden, and a standard field that is listed is shown only from the list (no duplicate). **Restore standard order** puts them back above your other fields in their original order. On the Org Chart profile card (the pop-up that opens when you click a person), listed email, phones and office follow the list; the department badge, the headcount line, and the manager when a "Reports to" chain is shown are never repeated; other built-ins (for example Username) follow the "Show on profile card" toggle. **Order the profile card separately** gives that card its own field order. The Directory search also matches the values of the configured fields.

### External People

Show people who are not in the Microsoft 365 directory — contractors, partners, vacancies — on the org chart. They also appear in the Employee Directory, search, headcounts, and exports, with an optional **External** badge (toggle: **Show "External" badge**, on by default). External people have no photo or presence.

There are two sources, and you can use either or both:

- **A CSV file** (best for more than a few people, or when you already keep them in a spreadsheet). Save a `.csv` file in a document library **on the same site collection** as the page and paste its link into **People CSV file** in the **External People** group. The first row must be a header row with these columns (matched case-insensitively):

  | Column | Required | Purpose | Also accepted as |
  |---|---|---|---|
  | `Name` | Yes | The person's name (rows with no name are skipped) | `Title`, `Full Name`, `Display Name` |
  | `JobTitle` | No | Job title | `Job Title`, `Position`, `Role` |
  | `Email` | No | Their own email — lets other external people report to them | `Mail`, `Email Address` |
  | `ManagerEmail` | Yes | Email or UPN of who they report to | `Manager Email`, `Manager`, `Reports To` |

  In Excel use **File → Save As → CSV UTF-8**. Comma-, semicolon-, and tab-separated files all work, and legacy "CSV" files with accented characters are read correctly. Up to 5,000 rows are read. The file is read with the viewer's own permissions, so everyone who views the page needs read access to it; no extra API permissions are required. Changes show up after **Refresh data** (or the next page load).
- **The inline editor** (**+ Add person**) in the same property pane group, for a handful of people — name, job title, optional email, and manager email. Each saved person collapses to just their name (a ⚠ appears next to it if something needs attention); click the name to open the fields again.

With **Use Demo Data** on, the file is still read, but the chart shows the demo people, so `ManagerEmail` values must match demo emails (e.g. `a.chen@contoso.com`) to be placed.

Each person is placed under whoever has the **manager email** — a directory user, or another external person by their **Email**. If that manager is hidden by a User Filter, they move up to the next visible manager, just like a directory user. If no one has the manager email, the pane shows a warning, and the person stays in the Directory but is not placed in the chart until the email is fixed.

### User Filters

| Setting | Default | Description |
|---|---|---|
| **Exclude accounts** | _(empty)_ | Comma-separated words or patterns — any user whose name, email, or UPN matches is hidden everywhere (e.g. `noreply, svc-, conf-`) |
| **Only show tenant users** | Off | Hides accounts with external email domains |
| **Hide Azure AD guest accounts** | On | Hides B2B guest accounts from all views |
| **Hide disabled accounts** | On | Hides accounts with blocked sign-in |
| **Hide accounts without a job title** | Off | Hides accounts with no job title set in Azure AD |
| **Hide accounts without a department** | Off | Hides accounts with no department set in Azure AD |
| **Hide accounts without a license** | On for newly added web parts, Off for existing ones | Hides rooms, shared mailboxes, and service accounts — anything with no Microsoft 365 license (unlicensed guests too). Requires the Graph API data source; SharePoint Search has no license data, so nothing is hidden there |

### Org Chart

| Setting | Default | Description |
|---|---|---|
| **Top-Level User** | _(required)_ | UPN or email of the root person (e.g. `ceo@company.com`) |
| **Levels to load below root** | 3 | How many hierarchy levels to fetch on initial load (1–8) |
| **Dotted-line manager attribute** | _(empty)_ | Optional on-premises AD extension attribute (`extensionAttribute1`–`15`) holding a secondary "dotted line" manager's email/UPN; shown on the profile card. Requires Graph API. |
| **Default Org Chart Zoom** | Auto-fit | Starting zoom: Auto-fit, or any whole percentage from 1% to 100% |

### Org Chart Features

Show or hide individual toolbar controls. All are visible by default.

| Setting | Default |
|---|---|
| **Find Me button** | On |
| **Layout toggle** | On |
| **Org stats bar** | On |
| **Department filter** | On |
| **User type filter** | On |

### Downloads

Show or hide the download buttons readers see. All are visible by default.

| Setting | Default | Description |
|---|---|---|
| **PDF download** | On | Org chart PDF choice (already unavailable inside Microsoft Teams) |
| **CSV / Excel download** | On | The Directory's download button and the org chart's CSV button |
| **Image download** | On | Org chart PNG and SVG choices |

### Directory

| Setting | Default | Description |
|---|---|---|
| **Department filter** | On | Show the Directory's department dropdown |
| **Office filter** | On | Show the Directory's office dropdown |
| **Max employees per page** | 50 | Cards shown per page (10–200) |

### Demo

| Setting | Default | Description |
|---|---|---|
| **Use Demo Data** | Off | Replaces live Microsoft 365 data with built-in sample employees |

### User Preferences (per-user, via ⚙ icon)

Each user can personalise their own experience. Settings are saved to `localStorage` and do not affect other users.

| Setting | Default | Description |
|---|---|---|
| **Card Size** | Medium | Small, Medium, or Large |
| **Font Size** | 100% | Personal text scale override (75%–175%) |
| **Show email** | On | Email address on directory and org chart cards |
| **Show phone** | On | Phone number on cards |
| **Show department** | On | Department badge on cards |
| **Show office location** | On | Office location on cards |
| **Manager levels shown** | 1 | Levels of the reporting chain shown above a focused person |
| **Compact cards** | Off | Reduces card height for denser views |

---

## Localization

The web part's interface (not your directory data) is translated into 30 languages: English, Spanish, French, German, Italian, Portuguese (Brazil & Portugal), Dutch, Swedish, Danish, Norwegian (Bokmål), Finnish, Polish, Czech, Hungarian, Romanian, Ukrainian, Russian, Greek, Chinese (Simplified & Traditional), Japanese, Korean, Arabic, Hebrew, Turkish, Hindi, Thai, Vietnamese, and Indonesian.

The displayed language is determined automatically by each signed-in user's Microsoft 365 display-language setting (`pageContext.cultureInfo`), or the SharePoint site's default language if the user hasn't set a personal preference — it does **not** depend on the operating system's language. Any language not in the list above falls back to English. Right-to-left mirroring for Arabic/Hebrew is not yet implemented (see [Limitations](#limitations)).

---

## Graph API Permissions

The web part requires two delegated Microsoft Graph permissions, approved once per tenant by a Global Administrator or SharePoint Administrator.

| Permission | Enables | Required |
|---|---|---|
| `User.Read.All` | User profiles, photos, org hierarchy, and manager data | Yes |
| `Presence.Read.All` | Live Teams presence badges (Available, Busy, Away, etc.) | Optional — without it everything works except the presence badges |

**To approve:**

1. Go to **SharePoint Admin Center** → **Advanced** → **API access**.
2. Find the pending requests for **Microsoft Graph — User.Read.All** and **Microsoft Graph — Presence.Read.All**.
3. Select each and click **Approve**.

> **Government cloud tenants (GCC High, DoD):** No configuration is needed. The web part calls Microsoft Graph through SharePoint's built-in Graph client, which automatically targets the correct Graph endpoint (`graph.microsoft.com`, `graph.microsoft.us`, etc.) for the cloud your tenant is registered in.

---

## Project Structure

```
SharePointSmartOrgChart/
├── config/                          # SPFx build configuration
├── demo/                            # Standalone demo tool
│   ├── index.tsx                    # Demo entry point
│   ├── webpack.demo.config.js       # Standalone webpack config
│   └── take-screenshots.js          # Puppeteer screenshot script
├── docs/
│   └── screenshots/                 # Auto-generated screenshots
├── sharepoint/solution/
│   └── smart-org-chart.sppkg        # Pre-built deployment package
├── src/
│   ├── services/
│   │   ├── GraphService.ts          # Microsoft Graph calls, photo caching, org tree builder,
│   │   │                            #   headcount, custom attributes
│   │   ├── ExternalPeopleCsvService.ts # Reads External People from a CSV file
│   │   ├── MockGraphService.ts      # Demo data service
│   │   ├── PdfExportService.ts      # PDF and CSV export
│   │   ├── persistentCache.ts       # IndexedDB-backed local cache for user/org data
│   │   └── requestUtils.ts          # Shared retry/backoff helper for Graph & SP requests
│   └── webparts/smartOrgChart/
│       ├── SmartOrgChartWebPart.ts  # Web part entry + property pane
│       ├── loc/                     # Localization: mystrings.d.ts + one .js per
│       │                            #   supported locale (30 languages)
│       └── components/
│           ├── SmartOrgChart.tsx    # Root component — header, view switcher
│           ├── colorUtils.ts        # Shared accent-color/contrast helpers (Custom theme)
│           ├── localeUtils.ts       # String formatting + effective-locale helpers
│           ├── EmployeeDirectory/   # Directory view (grid, list, filters, export)
│           ├── OrgChart/            # Chart view (all three layouts), split into focused
│           │                        #   modules: OrgTree, OrgNodeCard, PersonCard, DrillView,
│           │                        #   OrgChartToolbar, TreeCanvas (pan/zoom camera), orgTreeUtils,
│           │                        #   orgTheme, chartPersistence
│           └── SettingsPanel/       # User preferences panel
├── tests/                           # Puppeteer tests against the demo harness
├── USER-GUIDE.md                    # End-user documentation
├── CHANGELOG.md                     # Version history
└── LICENSE
```

---

## Key Dependencies

| Package | Purpose |
|---|---|
| `@microsoft/sp-webpart-base` | SPFx web part base class and property pane |
| `@fluentui/react` | Microsoft Fluent UI component library (8.x) |
| `react` / `react-dom` | UI rendering (17.0.1) |
| `puppeteer-core` | Headless browser for the demo screenshot tool (dev only) |

---

## Troubleshooting

**"Failed to load employees"** — Graph API permissions have not been approved. See [Graph API Permissions](#graph-api-permissions).

**Org Chart shows "User not found"** — Check that **Top-Level User** contains a valid UPN or email (e.g. `john.doe@company.com`), not a display name.

**New users or manager changes not appearing** — Switch the Data Source setting to **Graph API** or **Auto**. SharePoint Search can take hours to index changes. On the Graph data source, also try the **Refresh data** button in the header bar — data is cached locally for up to 4 hours between page loads.

**Custom Attributes show no value** — Confirm the Data Source is **Graph API** or **Auto** (SharePoint Search cannot read Entra ID attributes), that the field name is spelled correctly (see [Custom Attributes](#custom-attributes)), and that the field actually has a value set for that user in Azure AD.

**Disabled / former employees still showing** — Open the property pane → User Filters and enable **Hide disabled accounts**. Requires the Graph API data source; SharePoint Search does not expose account status.

**Meeting rooms, shared mailboxes, or service accounts appearing in the directory** — Enable **Hide accounts without a license** in User Filters (Graph API data source). Otherwise add the naming pattern (e.g. `conf-, room-`) to **Exclude accounts**. If room accounts have blocked sign-in, enabling **Hide disabled accounts** also removes them.

**Photos not loading** — User photos require `User.Read.All` to be approved. Verify that profile photos are set in Microsoft 365 admin.

**Build errors after `npm install`** — Ensure you are using Node.js 18. SPFx 1.18 is not compatible with Node 20+.

---

## Use in Microsoft Teams

The web part can run as a Teams tab or a personal app, using the same settings as on a SharePoint page.

1. Deploy the package to your tenant App Catalog (see [Installation](#installation-no-build-required)).
2. In the App Catalog, select the app and choose **Sync to Teams** in the ribbon.
3. In Teams, open a channel or chat and select **+ Add a tab**, then pick **Smart Org Chart** — or add it from **Apps** as a personal app.
4. Configure it from the tab's settings: the same property pane options apply.

In Teams the part follows the Teams theme: with the default **Modern** theme it switches to the dark look in Teams dark and high-contrast modes (a theme you pick explicitly is always kept). Because Teams blocks the pop-up that PDF printing uses, the **PDF** button is hidden there; the **CSV/Excel** exports still work. The Graph permissions are the same ones approved for SharePoint.

## Limitations

- Requires SharePoint Online (Microsoft 365). Not compatible with SharePoint Server on-premises.
- Org chart hierarchy is derived from the **Manager** field in Azure Active Directory. Users without a manager set will not appear in the chart tree.
- `User.Read.All` and `Presence.Read.All` are tenant-wide delegated permissions — a Global or SharePoint Administrator must approve them once for the whole tenant.
- Presence status requires users to be licensed for Microsoft Teams.
- User preferences (card size, font scale, etc.) are stored in browser `localStorage` and are not roamed across devices or browsers.
- User/org data is cached locally (in-memory and in the browser's IndexedDB) for up to 4 hours; use the **Refresh data** header button to force an immediate reload.
- Custom Attributes require the Graph API data source — SharePoint Search has no generic way to read Entra ID attributes.
- The SharePoint Search data source (also used when **Auto** falls back to it) cannot supply dotted-line managers, custom attributes, or account-enabled status, so **Hide disabled accounts** has no effect there. It also loads at most about 100,000 people; if a tenant is larger, a warning bar appears and Graph API is recommended.
- The cached directory is kept per signed-in user and per data source, so people sharing a browser profile never see each other's cached data.
- External People have no photo or presence, and are matched to managers by email only (never by name). The CSV file must be in a document library on the same site collection as the page and have the header row described under [External People](#external-people).
- Node.js 18 LTS is required to build from source. SPFx 1.18 is not compatible with Node 20+.
- Arabic and Hebrew interface text is fully translated, but the layout itself does not yet mirror right-to-left.

---

## Contributing

Pull requests are welcome. For major changes, please open an issue first to discuss what you would like to change.

---

## About

Originally created in May 2026 by Sean Regan.

Copyright (c) 2026 Vivity, Inc.

Part of SharePoint Smart Solutions, a software product brand of Vivity, Inc.

## Disclaimer

This software is provided "as is", without warranty of any kind, under the terms of the MIT License. To the extent
permitted by law, Vivity, Inc. and the authors are not liable for any loss or damage arising from its use. Review
results and any changes before you rely on them. This project is not affiliated with or endorsed by Microsoft.
SharePoint and Microsoft 365 are trademarks of Microsoft Corporation.

## License

[MIT](LICENSE) © 2026 Vivity, Inc.
