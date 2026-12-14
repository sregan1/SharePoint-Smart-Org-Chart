# Smart Org Chart — User Guide
**Version 1.6.1**

Smart Org Chart is a SharePoint web part that gives your organization two complementary views of its people data: a searchable **Employee Directory** and an interactive **Org Chart**, both powered by Microsoft Graph.

---

## Contents

1. [Getting Started](#1-getting-started)
2. [Header Bar](#2-header-bar)
3. [Employee Directory](#3-employee-directory)
4. [Org Chart](#4-org-chart)
   - [Drill-Down Layout](#drill-down-layout)
   - [Tree Layouts (Vertical & Horizontal)](#tree-layouts-vertical--horizontal)
   - [Toolbar](#org-chart-toolbar)
5. [Person Profile Card](#5-person-profile-card)
6. [User Preferences](#6-user-preferences)
7. [Exporting](#7-exporting)
8. [Admin Configuration](#8-admin-configuration)
   - [Custom Attributes](#custom-attributes)
   - [External People](#external-people)
9. [Themes](#9-themes)
10. [Languages](#10-languages)
11. [Tips](#11-tips)

---

## 1. Getting Started

Add the **Smart Org Chart** web part to any modern SharePoint page. On first use, an admin must open the property pane (pencil icon → edit web part) and set the **Top-Level User** field to the UPN or email of the person who should appear at the root of the org chart (typically the CEO or department head). If you open the Org Chart before that is set, the chart asks you to pick a root; as an editor, the person you pick is saved into the **Top-Level User** setting for you. To try the web part first, turn on **Use Demo Data** in the property pane — it fills in the sample CEO.

![Overview of the Smart Org Chart web part showing the header bar and a vertical org chart tree](screenshots/01-overview.png)

---

## 2. Header Bar

The header bar is always visible at the top of the web part.

![Header bar with logo, view title, and action buttons](screenshots/02-header-bar.png)

| Element | Description |
|---|---|
| **Logo** | Company logo configured by the admin (optional) |
| **App / View title** | Company name (if set) and the name of the current view |
| **Refresh data** | Reloads data from Microsoft Graph (or SharePoint Search), bypassing the local cache. Hover or focus the button to see when data was last loaded. Data is normally cached for up to 4 hours, so use this if you know something changed (a new hire, a manager update) and don't want to wait. |
| **View toggle** | Switches between Employee Directory and Org Chart |
| **Settings gear** | Opens the [User Preferences](#6-user-preferences) panel |

---

## 3. Employee Directory

The Employee Directory displays your organization's people as a paginated grid of cards.

![Employee Directory showing the A–Z filter bar, search box, and employee cards](screenshots/03-directory-overview.png)

### A–Z filter

Click any letter in the alphabet bar to filter the list to employees whose first name (or last name) starts with that letter. Use the small **First Name / Last Name** button at the right end of the bar to switch which part of the name is filtered. Last Name also sorts the whole list by last name, so you can see the change even with **All** selected. Your choice is remembered. Click the active letter again, or click **All**, to clear the filter.

![Alphabet filter bar with the letter S selected](screenshots/04-directory-alpha-filter.png)

### Search

Type in the search box above the alphabet bar to filter by name, job title, department, email, office, phone number, or the value of any field shown on the cards. Results update as you type and can be combined with the A–Z filter.

### Department and office filters

Dropdown filters for **Department** and **Office** appear in the toolbar whenever your organization has more than one distinct value for that field. **Department** lets you tick several departments at once. If your admin marked a [Custom Attribute](#custom-attributes) as **Filter by this field**, it gets its own multi-select dropdown too (for example City). Your admin can hide the Department or Office dropdown. Use **Clear** to reset every active filter (search, letter, department, office, and field filters) at once.

### Contact actions

Each card and list row has a **⋯** menu with quick actions: **Call in Teams**, **Schedule a Teams meeting**, **Download contact (vCard)** to add the person to your address book, and **Open Microsoft 365 profile**.

### Shareable links

Your search, letter, filters, and page are kept in the page address, so you can bookmark a filtered view or send the link to a colleague and they will see the same list. (This assumes one Directory per page.)

### Employee cards

Each card shows the employee's profile photo (or their initials if no photo is available), name, job title, and any additional fields you have enabled in [User Preferences](#6-user-preferences): email address, phone number, department, and office location.

If your admin has configured any [Custom Attributes](#custom-attributes), those appear as extra fields on the card too (e.g. Employee ID, City, Cost Center). You can switch any of them off for yourself in [User Preferences](#6-user-preferences). Your admin can also put the standard fields (department, office, email, phone) in that list to choose their order and labels; in that case the card shows them as the admin set them up, and you switch them on or off with their own switch in Preferences.

![Close-up of an employee card with photo, name, title, email and department](screenshots/05-directory-card.png)

Click any card to open the [Person Profile Card](#5-person-profile-card).

### List view

Toggle between the card grid and a compact list view using the view buttons above the alphabet bar. Any configured Custom Attributes appear as extra columns. Click a column heading to sort by it — click again to reverse the order, and a third time to return to the default order. Empty values always sort last. If the list is wider than the space available on the page, scroll sideways within the list to see the remaining columns. For the most room, ask the page owner to place the web part in a full-width section.

![Employee Directory in list view showing a compact single-row layout per person](screenshots/17-directory-list.png)

**Choose and reorder the columns.** In list view a **Columns** button appears next to the view buttons. It opens a small panel with every column your admin has made available:

- Untick a column to hide it — an easy way to avoid sideways scrolling.
- Use the **▲ / ▼** buttons to move a column up or down; the list shows the columns from left to right.
- **Reset to default** puts the columns back the way your admin set them.

The **Name** column is always shown first and the chat button always last. Your choices are saved in this browser, apply only to you, and also clear when you use **Reset to Defaults** in [User Preferences](#6-user-preferences). If you hide the column the list is sorted by, the list goes back to its default order. Columns your admin adds later appear at the end of your list. The Excel/CSV download is not affected by which columns you hide.

![The Columns panel open in list view, with Office hidden and Email moved up](screenshots/20-directory-columns.png)

### Card sizes

Three card sizes are available in User Preferences:

| Size | Best for |
|---|---|
| **Small** | Browsing a large number of people at once |
| **Medium** | Balanced view (default) |
| **Large** | Accessibility or touch-friendly use |

### Pagination

Navigation arrows and a page indicator appear at the bottom of the directory when there are more employees than the configured page size (set by the admin in the property pane).

---

## 4. Org Chart

The Org Chart displays your organization's reporting hierarchy. Three layouts are available, switchable from the toolbar.

### Drill-Down Layout

The default layout. Shows one level of the hierarchy at a time, starting from the root person.

![Drill-down org chart showing the CEO card and their direct reports in a grid](screenshots/06-orgchart-drill.png)

**Navigating:**

- **Click a person's card** (or their expand button) to drill into their direct reports.
- The **breadcrumb bar** at the top shows your current path. Click any name in the breadcrumb to jump back up.
- Click the **house icon** at the left of the breadcrumb to return to the root.

![Drill-down breadcrumb showing CEO → VP Engineering → Director Backend](screenshots/07-orgchart-drill-breadcrumb.png)

Each card shows the number of direct reports, plus the total headcount below that person (across every level) when it's larger than the direct-report count. Cards with no reports open the [Person Profile Card](#5-person-profile-card) when clicked.

### Tree Layouts (Vertical & Horizontal)

The vertical and horizontal tree layouts display the full loaded hierarchy simultaneously.

![Vertical tree org chart showing the full hierarchy from CEO downwards](screenshots/08-orgchart-vertical.png)

![Horizontal tree org chart showing the full hierarchy spreading left-to-right](screenshots/18-orgchart-horizontal.png)

**Expanding and collapsing:**

- Click the **chevron button** at the bottom of a card to expand or collapse that branch.
- Use **Expand All** / **Collapse All** in the toolbar to expand or collapse every node at once. **Expand All** fetches the complete organization, loading any levels that have not yet been retrieved from Microsoft Graph.

**Panning:** Click and drag anywhere on the chart to move around in any direction — the chart behaves like a map and stays inside its frame, with no scrollbars.

**Opening view:** a small organization opens fitted to the web part. A large one opens at a readable zoom (60%) looking at the top of the chart — the root card at the top-center of Org Chart, or the top-left of Left to Right — instead of shrinking everything to an unreadable overview. Click **Fit entire chart** whenever you want the whole picture.

**Zooming:** Turn the mouse wheel to zoom in or out around the pointer, use the **+** / **−** buttons in the toolbar, or type a percentage (1–150) into the zoom box. **Fit entire chart** shows the whole organization at once, and the reset button returns to the default zoom (Auto-fit, or whatever fixed zoom your admin has configured). Expanding a branch keeps your current view, and the chart remembers where you left it: when you come back to a tree layout or reload the page, it opens at the same position and zoom (re-centering on a different person, or using the reset button, starts fresh).

**On a phone or tablet:** the chart starts inactive so it never blocks scrolling the page. Tap **Explore chart** to pan with one finger and pinch to zoom, then tap **Done** (or press Escape) to go back to normal scrolling.

**Minimap:** when the chart is larger than the view, a small overview appears in the corner. Click it, or drag inside it, to move around quickly.

**Extra lines on cards:** if your admin ticked **Show on tree cards** for a Custom Attribute, up to three of those fields appear as extra lines on every card in the tree layouts.

**Keyboard navigation:** Click a card to give it keyboard focus, then use **Arrow Up/Down/Left/Right** to move between cards and **Home**/**End** to jump to the first or last card at that level. Each card also shows the total headcount below that person, in addition to their direct-report count.

### Org Chart Toolbar

The toolbar appears above the chart and contains the following controls (some may be hidden by the admin):

![Org chart toolbar showing search, Find Me, layout picker, stats, filters and zoom](screenshots/09-orgchart-toolbar.png)

| Control | Description |
|---|---|
| **Search box** | Search all people in the org. A live dropdown shows up to 8 matching people; click a result, or use **Arrow Up/Down** and **Enter**, to focus the chart on that person. In tree mode, matching cards are highlighted in the chart. |
| **Expand All / Collapse All** | Right end of the toolbar, next to the zoom controls. Available in tree modes only. Expand All loads and shows the entire organization. |
| **Find Me** | Centers the org chart on your own profile. |
| **View from person…** | Type a name to temporarily re-root the chart at any person. The chart reloads from that person downward. Click the × to return to the default root. |
| **View** | Opens the layout picker to switch between Org Chart, Drill-Down, and Left to Right. |
| **Stats bar** (chart icon) | Toggles a summary bar showing total people, members, guests, and departments. |
| **Department filter** (tools icon) | Shows checkboxes to show only selected departments. A badge on the button shows how many filters are active. |
| **User type filter** (funnel icon) | Toggles visibility of Regular members and Guest users. |
| **Download or print** (download icon) | One button that opens a menu of formats; pick one. **Download as PDF** opens the print dialog for the chart — choose **Save as PDF**. Allow pop-ups for the site if nothing opens. Not available inside Microsoft Teams. |
| &nbsp; | **Download as CSV spreadsheet** saves the currently visible org chart as a CSV file. |
| &nbsp; | **Download chart as PNG / SVG image** saves the visible tree as a picture. Photos are replaced by initials, and a very large chart is scaled down for PNG. Tree layouts only. |
| **Zoom controls** | Visible in tree modes only. Zoom from 1% to 150% with **+** / **−**, by typing a percentage, or with **Fit entire chart** / reset. |

#### Stats bar

![Stats bar showing 312 people, 290 members, 8 guests, 6 departments](screenshots/10-orgchart-stats.png)

#### Department filter

![Department filter dropdown showing checkboxes for Engineering, HR, Finance, Sales](screenshots/11-orgchart-deptfilter.png)

---

## 5. Person Profile Card

Click any employee card (in either the Directory or Org Chart) to open their full profile.

![Person profile card showing photo, name, title, department badge, email, phone, office, manager chain and action buttons](screenshots/12-person-card.png)

The profile card shows:

- **Profile photo** and **presence status** (Available, Busy, Away, etc.) pulled from Microsoft Teams
- **Name, job title, and department**
- **Direct and total reports** — e.g. "8 direct reports · 33 total" — shown when the person manages anyone
- **Email, phone numbers, and office location** — in their usual spot, unless your admin has added them to the field list, in which case they appear in the order and with the labels the admin chose
- **Custom Attributes** — any Entra ID fields your admin has configured to show here (see [Custom Attributes](#custom-attributes)), such as Employee ID or Cost Center. Your admin can give this card its own field order, separate from the Directory's.
- **Disabled / Guest / External badges** where applicable
- **Reports to** — the person's manager chain up to 8 levels, shown as clickable chips. Click any chip to jump to that manager.
- **Dotted line** — if your admin has configured a dotted-line manager attribute, this person's secondary/dotted-line manager and any dotted-line reports appear here as clickable chips (↑ for their dotted-line manager, ↓ for dotted-line reports)
- **Action buttons:** Chat in Teams, Email, and Focus (re-centers the org chart on this person)

Press **Escape** or click the overlay to close the card.

---

## 6. User Preferences

Click the **gear icon** in the header bar to open the Preferences panel. All settings here are personal — they are saved to your browser and do not affect other users.

![User Preferences panel open showing all settings](screenshots/13-preferences-panel.png)

### Directory

| Setting | Options | Description |
|---|---|---|
| **Card Size** | Small, Medium, Large | Controls the size of employee cards |
| **Font Size** | 75% – 175% | Scales all text in the web part. Useful for accessibility or high-density displays. |

### Cards & Fields

These toggles control what appears on employee cards in **both** the Employee Directory and the Org Chart node cards.

| Setting | Default | Description |
|---|---|---|
| **Email address** | On | Show the email address on each Directory card. Not shown here when your admin has added email to the field list — it then has its own switch in the list of configured fields below. |
| **Phone number** | On | Show the phone number on each Directory card. Replaced by its own switch(es) when your admin has added the phone fields to the field list. |
| **Department** | On | Show the department badge on each card |
| **Office location** | On | Show the office location on each card |
| **Each custom field** | On | One switch per field your admin configured (for example Employee ID). Turn a field off to hide it for you everywhere it appears. |

### Org Chart

| Setting | Default | Description |
|---|---|---|
| **Manager levels shown** | 1 | When you focus the chart on a specific person, how many levels above them to show in the ancestor breadcrumb trail (0–5) |
| **Compact cards** | Off | Reduces card height; useful for seeing more of the chart at once |

Click **Save** to apply changes. **Cancel** closes the panel without applying unsaved changes. **Discard Changes** reverts every setting on this panel back to your last-saved values without closing the panel. **Reset to Defaults** puts every setting back to the standard values (click **Save** to keep them).

> Your preferences (including the last active view, chart layout, and filters) are remembered across page reloads.

---

## 7. Exporting

### Export Org Chart to PDF

Click the **Download or print** button in the org chart toolbar and choose **Download as PDF** to open the print dialog for the currently visible chart, then choose **Save as PDF** as the printer. (Allow pop-ups for the site if nothing opens. The button is hidden inside Microsoft Teams — use PNG, SVG, or CSV there.)

- **Drill-Down mode:** exports the current person's header and their direct reports.
- **Tree modes (Org Chart / Left to Right):** exports all currently loaded and expanded nodes.

> To include deeper levels in the export, click **Expand All** in the toolbar before exporting.

### Export Directory to CSV

Click the **Export** button in the Employee Directory toolbar to download the current filtered list as a CSV file that opens directly in Excel. The exported columns match your visible field preferences (name, title, department, office, email, phone) and include any configured Custom Attribute columns.

### Export Org Chart to CSV

Click the **Download or print** button in the org chart toolbar and choose **Download as CSV spreadsheet** to download the currently visible org chart tree as a CSV file.

### Export Org Chart to PNG or SVG

In the tree layouts, click the **Download or print** button in the toolbar and choose **PNG** or **SVG** to download the visible tree as a picture. Use SVG for a sharp image that scales to any size (it opens in a browser, PowerPoint, or a design tool). Photos are replaced by initials; a very large organization is scaled down for PNG.

---

## 8. Admin Configuration

Open the SharePoint property pane (**Edit** → click the web part → pencil icon on the side) to configure the web part for your site. These settings apply to everyone viewing the page, and most take effect immediately as you change them — no page reload required. **General** and **Card Fields** are open by default; every other group is collapsed until you expand it. The groups run in the order you will most likely need them: General, Card Fields, Visual Style, Branding, User Filters, External People, Org Chart, Org Chart Features, Directory, Demo.

> The property pane only exists inside SharePoint's edit mode, so it isn't included in this guide's screenshots — open the pencil icon on your own page to see it.

### General

| Setting | Description |
|---|---|
| **Default View** | Which view opens when a user first loads the page (Employee Directory or Org Chart). Users can switch views and their choice is remembered. |
| **Top-Level User** | UPN or email of the person at the root of the org chart (e.g. `ceo@company.com`). If you leave it empty, the Org Chart asks the editor to pick a root and then saves that choice here. |
| **Data Source** | Where people data comes from — see [Data Source](#data-source). |

### Branding

| Setting | Description |
|---|---|
| **App Title** | Text shown in the header bar alongside the current view name (e.g. "Contoso"). |
| **Logo URL** | Full URL to a PNG, SVG, or JPG logo file. Open the image in your browser and copy the address bar URL. SharePoint "Copy link" sharing URLs will not work. |
| **Employee Directory View Label** | Overrides the "Employee Directory" name shown in the header bar and view-toggle tooltip. Leave blank to use the default name (or its localized equivalent — see [Languages](#10-languages)). Type `[blank]` to hide the label entirely instead — the header still shows its icon, and the view-toggle tooltip still names the view for accessibility. |
| **Org Chart View Label** | Overrides the "Org Chart" name shown in the header bar and view-toggle tooltip. Leave blank to use the default name, or type `[blank]` to hide it entirely (same behavior as above). |

### Visual Style

| Setting | Options | Description |
|---|---|---|
| **Chart Theme** | Modern, Minimal, Corporate, Dark, Custom | Color scheme for employee cards and the org chart. See [Themes](#9-themes). |
| **Default Font Size** | 75% – 175% | Starting text scale for all users. Users can override this in their own Preferences. |
| **Default Org Chart Layout** | Org Chart, Drill-Down, Left to Right | The layout shown when a user opens the chart for the first time. Their choice is remembered after that. |

When **Chart Theme** is set to **Custom**, an accent-color picker appears with:
- A color swatch, a hex text field, and separate R/G/B number fields — all stay in sync with each other.
- A live contrast check showing whether white text on your chosen color meets accessibility contrast guidelines. Text that would otherwise be hard to read (department badges, links, job titles) automatically uses a readable shade of your color instead of the raw color.

Your chosen accent color applies throughout the web part — employee cards, the org chart, and the [header bar](#2-header-bar) itself, which switches from the default blue to your accent color (with automatically readable text) whenever the Custom theme is active.

### Data Source

Controls where user and org data is loaded from.

| Option | Description |
|---|---|
| **Auto** (default) | Tries Microsoft Graph first; falls back to SharePoint Search if Graph is unavailable. Recommended for most tenants. |
| **Graph API** | Always reads directly from Azure Active Directory. New users and manager changes appear immediately — no indexing delay. |
| **SharePoint Search** | Uses the SharePoint People Search index. Changes can take hours to appear. Provided for backwards compatibility. |

> **Graph API is strongly recommended.** It is real-time and ensures that new starters, leavers, and reporting-line changes are reflected immediately.

> **Data is cached locally for up to 4 hours** so the web part doesn't re-download the whole directory every time a page loads. If you know something changed and don't want to wait, click **Refresh data** in the [header bar](#2-header-bar).

### Custom Attributes

In the property pane this group is called **Additional Card Fields**. It is where you add more details to the Directory cards, the list columns, the profile card, and the org chart tree cards — for example a manager, a mobile number, an Employee ID, or a cost center stored in an on-premises AD extension attribute. Built-in fields (manager, mobile, business phone, department, office, email, username, direct report count) work with every data source; other Entra ID attributes require the **Graph API** or **Auto** data source, because SharePoint Search has no generic way to read them.

For each field (up to 20), choose it from the list and configure:

| Field | Description |
|---|---|
| **Attribute name** | The field to show, picked from three groups: **Built-in fields**, **Entra ID attributes** (such as `employeeId`, `companyName`, `city`, `state`, `country`, `postalCode`, `employeeHireDate`), and **Extension attributes** (`extensionAttribute1` through `extensionAttribute15`). |
| **Display label** | The friendly name shown to users, e.g. "Cost Center" for `extensionAttribute3`. |
| **Show in Directory** | Adds the field to Employee Directory cards and as a column in list view. |
| **Show on profile card (Org Chart pop-up)** | Adds the field to the person profile card — the pop-up that opens when someone clicks a person in the org chart. |
| **Filter by this field** | Adds a multi-select dropdown for the field to the Directory toolbar. |
| **Show on tree cards (max 3)** | Adds the field as an extra line on every org chart tree card. Only three fields can use this; once three are on, the box is disabled for the others until you turn one off. |

Each field also shows a one-line summary ("Shown on: Directory · Profile card …"). Click it to fold the options away; a long list opens folded. Use **+ Add attribute** to add a field, the **▲ / ▼** buttons to set the order, and **×** to remove one. A value is only shown for a person if that field actually has data in Azure AD — empty values are hidden rather than shown blank.

**Standard fields (email, phone, department, office).** By default these sit in a fixed spot on the Directory card, ahead of your configured fields, and readers switch them on or off in Preferences. To choose their order, rename them, or hide one for everyone, add them to this list:

- **+ Add standard fields** adds department, office, email, business phone and mobile phone (the ones not already listed), above your other fields and in the Directory card's usual order. Each can then be moved, relabeled, or limited to certain places like any other field.
- **Restore standard order** (the link under the buttons) moves the standard fields back to the top in that original order. Your other fields keep their relative order and nothing is deleted. It is grayed out when the list is already in that order.
- A standard field that is in the list is shown **only** at its position in the list, and only where its boxes are ticked. Untick **Show in Directory** to hide it on the Directory cards for everyone. Readers then use that field's own switch in Preferences instead of the fixed Email/Phone toggles.
- On the profile card, department stays in the header badge and the report count stays on its own line, so listing those two does not add a second copy.

**Separate order for the profile card.** The **profile card** is the pop-up that opens when someone clicks a person in the org chart. Normally it uses the same field order as the list above. Tick **Order the profile card separately** to give it its own order: a short list of the fields it shows appears, with ▲ / ▼ buttons. Fields you add later are placed after the ones you ordered; unticking the box returns the card to the main order.

![The Additional Card Fields editor with the standard fields added above the custom ones, the Restore standard order link, and Order the profile card separately ticked with its own list](screenshots/19-field-list-editor.png)

### External People

Show people who are not in your Microsoft 365 directory — contractors, partners, or open positions — on the org chart. In the **External People** group, add them from a CSV file, with the inline editor, or both. They appear in the org chart, the Employee Directory, search, headcounts, and exports. By default each one carries an **External** badge (turn it off with **Show "External" badge**). External people have no photo, presence, or Chat/Email actions.

**From a CSV file** — save a `.csv` file in a document library on the same site collection as the page, and paste its link into **People CSV file**. The first row must be a header row (not case-sensitive):

| Column | Required | Description |
|---|---|---|
| `Name` | Yes | The person's name. Rows with no name are skipped. (Also accepted: `Title`, `Full Name`, `Display Name`.) |
| `JobTitle` | No | Their job title. (Also: `Job Title`, `Position`, `Role`.) |
| `Email` | No | Their own email. Lets other external people report to them. (Also: `Mail`, `Email Address`.) |
| `ManagerEmail` | Yes | Email or UPN of the person they report to. (Also: `Manager Email`, `Manager`, `Reports To`.) |

In Excel, save with **File → Save As → CSV UTF-8**. Comma-, semicolon-, and tab-separated files all work, and older "CSV" files with accented characters are read correctly. Up to 5,000 rows are read. The pane shows how many people were read and lists any missing columns or the link problem. Everyone who views the page needs permission to open the file. After you edit it, click **Refresh data** in the [header bar](#2-header-bar) (or reload the page) to see the change.

**With the inline editor** — click **+ Add person** and enter a name, job title, an optional email, and the email of the person they report to. Once someone is entered, their row collapses to just their name; click it to open the fields again. A ⚠ next to a name means the row needs attention — an invalid email, or a manager email that matches no one. Use **×** to remove someone. Changes apply immediately.

**With Use Demo Data on** — the CSV file is still read, but the people in the chart are the demo people, so the `ManagerEmail` values must match demo emails (for example `a.chen@contoso.com`) for anyone to be placed.

**Who they report to** — each person is placed under whoever has the manager email: a directory user, or another external person (matched by that person's **Email**). If the manager is hidden by a [User Filter](#user-filters), the person moves up to the next visible manager. If no one has that email, the pane shows a warning; the person still appears in the Directory but is not placed in the chart until you fix the email.

### User Filters

These filters are applied globally — hidden users do not appear in the directory, the org chart, stats, or search results.

| Setting | Default | Description |
|---|---|---|
| **Exclude accounts** | _(empty)_ | Comma-separated words or patterns (case-insensitive). Any user whose display name, email, or UPN contains one of these is hidden. Useful for removing shared mailboxes (`noreply`), service accounts (`svc-`), or room mailboxes (`conf-`). |
| **Only show tenant users** | Off | When on, hides accounts whose email domain does not match your organization's domain. Removes external gmail.com, hotmail.com, and other personal email accounts. |
| **Hide Azure AD guest accounts** | **On** | Hides B2B guest accounts (users from other organizations invited to your tenant). |
| **Hide disabled accounts** | **On** | Hides accounts with blocked sign-in — typically former employees or deactivated service accounts. Requires the Graph API data source. |
| **Hide accounts without a job title** | Off | Hides any account that has no job title set in Azure AD. Useful for removing shared mailboxes and system accounts that don't have profile data. |
| **Hide accounts without a department** | Off | Hides any account that has no department set in Azure AD. |

> The **Hide disabled accounts** and **Hide guest accounts** filters are **on by default** for new web part instances.

> If a hidden account had direct reports, those reports are automatically re-linked to the next visible manager above them — hiding an account never orphans part of the org chart.

### Org Chart

| Setting | Description |
|---|---|
| **Levels to load below root** | How many hierarchy levels to fetch on initial load (1–8). Higher values load more data upfront; lower values are faster but require more click-through to explore deep branches. |
| **Dotted-line manager attribute** | Optional. The name of an on-premises AD extension attribute (`extensionAttribute1` through `extensionAttribute15`) that holds a secondary "dotted line" manager's email or UPN. When set, that secondary reporting relationship appears in the [Person Profile Card](#5-person-profile-card). Requires the Graph API data source. |
| **Default Org Chart Zoom** | Starting zoom level for the org chart: Auto-fit (default), or any whole percentage from 1% to 100%. When set to a fixed value, the chart opens at that zoom rather than fitting to the visible area. |

### Org Chart Features

These toggles show or hide individual toolbar buttons and features. Hide controls that are not relevant to your users to simplify the interface.

| Setting | Default |
|---|---|
| Find Me button | On |
| Layout toggle | On |
| Org stats bar | On |
| Department filter | On |
| User type filter | On |

### Downloads

These toggles decide which download buttons readers see. Turn one off if you do not want people to export your organization's data. All are on by default.

| Setting | What it hides |
|---|---|
| PDF download | The PDF choice in the org chart's Download menu |
| CSV / Excel download | The download button in the Directory and the CSV choice in the org chart's Download menu |
| Image download | The PNG and SVG choices in the org chart's Download menu (the menu button disappears when every format is hidden) |

Hiding the buttons removes the convenient exports; it does not stop someone from copying what they can see on screen.

### Directory

| Setting | Description |
|---|---|
| **Department filter** | Show or hide the Directory's department dropdown. On by default. |
| **Office filter** | Show or hide the Directory's office dropdown. On by default. |
| **Max employees per page** | How many employee cards to show per page (10–200). |

### Demo

| Setting | Description |
|---|---|
| **Use Demo Data** | When on, replaces live Microsoft 365 data with sample employees. Useful for testing or demonstrations without real user data. The dataset size (150 / 500 / 1,000 people) can be changed from the Preferences panel. If **Top-Level User** is empty, turning this on fills it in with the sample CEO automatically. If a real person is already saved there, the chart shows the sample CEO while demo is on and your saved value returns when you turn it off. |

---

## 9. Themes

The **Chart Theme** property controls the visual appearance of employee cards and the org chart. All five themes support the same set of features.

| Theme | Description |
|---|---|
| **Modern** (default) | White cards with accent colors matching your SharePoint site theme |
| **Minimal** | Clean flat design with a subtle left-border accent; low visual noise |
| **Corporate** | Unified blue palette, consistent with a formal enterprise look |
| **Dark** | Dark navy background, ideal for digital signage or low-light environments |
| **Custom** | Pick your own accent color with a color picker (hex or RGB) — see [Admin Configuration → Visual Style](#8-admin-configuration) |

| Modern | Minimal |
|---|---|
| ![Modern theme](screenshots/15-theme-modern.png) | ![Minimal theme](screenshots/15-theme-minimal.png) |
| **Corporate** | **Dark** |
| ![Corporate theme](screenshots/15-theme-corporate.png) | ![Dark theme](screenshots/15-theme-dark.png) |
| **Custom** | |
| ![Custom theme with a user-chosen accent color](screenshots/15-theme-custom.png) | |

---

## 10. Languages

Smart Org Chart's interface (labels, buttons, tooltips, error messages) is available in **30 languages**, listed below. Which one you see is decided automatically — it follows **your Microsoft 365 display-language setting** (or the SharePoint site's default language if you haven't set a personal preference). It does **not** depend on your computer's operating-system language: two people using the same English Windows PC will each see the web part in their own configured Microsoft 365 language. If your language isn't in the list below, the web part falls back to English.

| Region | Languages |
|---|---|
| Western Europe | English, Spanish, French, German, Italian, Portuguese (Brazil & Portugal), Dutch |
| Nordics | Swedish, Danish, Norwegian (Bokmål), Finnish |
| Central / Eastern Europe | Polish, Czech, Hungarian, Romanian, Ukrainian, Russian, Greek |
| East Asia | Chinese (Simplified & Traditional), Japanese, Korean |
| Middle East / South Asia | Arabic, Hebrew, Turkish, Hindi |
| Southeast Asia | Thai, Vietnamese, Indonesian |

> Employee names, job titles, and departments always display exactly as stored in Microsoft 365 — the web part translates its own interface text only, not your organization's directory data.

> Right-to-left mirroring for Arabic and Hebrew is not yet supported — the interface text is correctly translated, but the layout itself still reads left-to-right.

---

## 11. Tips

- **Find someone fast:** Use the search box in the org chart toolbar — it searches across the entire organization, not just the loaded levels.
- **Explore a sub-tree:** Use **View from person…** in the org chart toolbar to temporarily re-root the chart at any person. Great for exploring a specific department or team without changing the admin configuration.
- **See the whole org:** Click **Expand All** in the tree toolbar. The web part will load every level from Microsoft Graph and expand them automatically.
- **Navigate deep hierarchies:** In drill-down mode, click through cards to explore; use the breadcrumb to jump back up without reloading the tree.
- **Compare departments:** Use the department filter to isolate one or more teams in the org chart. Ancestor nodes remain visible so you can see the full reporting chain above any matching person.
- **Presence badges:** Presence status (green = Available, red = Busy, yellow = Away) updates every 60 seconds from Microsoft Teams.
- **Export the directory:** Click **Export** in the directory toolbar to download the current filtered list as a CSV file for use in Excel.
- **Export the org chart:** Use the **PDF**, **PNG**, or **SVG** button in the org chart toolbar to save the currently visible chart. For a complete export, click **Expand All** first.
- **Share a filtered list:** Filter the Directory, then copy the page address — anyone who opens it sees the same search, letter, and filters.
- **Hide what you do not need:** Open the gear icon to switch off any card field for yourself, or **Reset to Defaults** to start over.
- **Hide room mailboxes:** If meeting rooms appear in the directory, add their naming pattern (e.g. `conf-`) to **Exclude accounts** in the property pane.
- **See who's a big team vs. a big org:** The headcount shown on cards and profiles has two numbers — direct reports and total reports across every level below them — so you can tell a manager with a small direct team but a large overall organization apart from an individual contributor.
- **Data feels stale?** Click **Refresh data** in the header bar to force a reload instead of waiting for the local cache to expire.
- **Navigate the tree with a keyboard:** In the Org Chart or Left to Right layouts, click a card once and then use the arrow keys to move around without a mouse.
