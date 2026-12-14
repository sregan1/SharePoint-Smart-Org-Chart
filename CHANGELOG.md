# Changelog

All notable changes to Smart Org Chart are documented here.

---

## [1.6.1] — 2026-12-14

### Added
- **Directory filter toggles** — the **Directory** group in the web part properties now has **Department filter** and **Office filter** toggles, so an admin can hide either dropdown in the Employee Directory toolbar. Both are on by default, so existing pages are unchanged.

### Changed
- **Layout names and icons** — the layout formerly called *Top Down* is now **Org Chart** and uses the org chart icon; **Drill-Down** now uses the down arrow. Left to Right is unchanged. The layout picker and the default layout setting use the new names and icons.
- Translated the new and renamed strings in all 29 non-English locales.

---

## [1.6.0] — 2026-12-08

### Added
- **One Download menu in the org chart toolbar** — the separate PDF, CSV, PNG and SVG buttons are now a single Download button that opens a menu of formats (keyboard accessible; Escape closes it). Formats an admin has hidden don't appear, and the button disappears when none are left.
- **Downloads group in the web part properties** — three toggles let you hide the PDF, CSV/Excel and image (PNG/SVG) download buttons in the Directory and org chart. All are on by default, so existing pages are unchanged.
- **Clearer settings** — the property pane now opens on General and Additional Card Fields, with a start-here hint; card-field options are labeled "Show on profile card (Org Chart)" and "Show on tree cards (max 3)" (the 4th is disabled with a reason), each field shows a one-line "Shown on: ..." summary, and long lists open collapsed. Readers can switch individual configured fields off, and reset all preferences, in the Preferences panel.
- **Test harness** — ten suites (`npm test`, parallel, one demo build) cover the Directory, Org Chart, property pane editor, web part host, services, CSV reader and all 30 locale files.
- **Configurable, orderable card fields** — the Custom Attributes list now has a field picker (built-in fields, Entra ID attributes, extension attributes) and ▲/▼ buttons to set the order. New built-in fields: manager, mobile, business phone, department, office, email, username, and direct report count. They work with every data source, appear on Directory cards and list columns, and the Directory search and Excel/CSV export include them. Up to 20 fields.
- **Hide accounts without a license** — a User Filters option (Graph API) that hides rooms, shared mailboxes, and service accounts. On for newly added web parts; existing pages are unchanged.
- **Sortable Directory list columns** — click a column header to sort ascending, descending, or back to the default order.
- **Microsoft Teams support** — the part follows Teams (and dark SharePoint section) themes, has Teams app icons, and hides the print-based PDF button in Teams. See the README's Microsoft Teams section.
- **Multi-select department filter**, plus multi-select filters for any configured field marked **Filter by this field**.
- **Shareable Directory links** — search, letter, filters and page are kept in the page URL (`socq`, `socl`, `socd`, `soco`, `socp`, `socf_<id>`). Assumes one Directory per page.
- **Contact actions** on Directory cards and list rows — call in Teams, schedule a Teams meeting, download a vCard, and open the Microsoft 365 profile.
- **PNG and SVG export** of the org chart (drawn from the visible tree; initials instead of photos), and a **minimap** that appears when the chart is larger than the view; click or drag it to move.
- **Fields on org chart cards** — mark a field **Show on chart cards** to add it as an extra line on each card (first three are used).
- Translated the new strings in all 29 non-English locales.
- **Warning when the directory is incomplete** — a bar appears if a very large tenant exceeds the people-search paging limit.
- **Property pane validation** for the logo URL and the dotted-line attribute.
- **CI build** on pull requests, and the release workflow now fails if the tag doesn't match `package.json` and `package-solution.json`.

- **Standard fields in the field list** — email, phone, department and office can now be added to the Additional Card Fields list, so they can be reordered, relabeled or hidden like any other field. A listed standard field is shown from the list only (no duplicate) on the Directory cards, list columns, Excel export and profile card; readers get that field's own switch in Preferences, and the fixed Email and Phone toggles are hidden while the fields are listed. **+ Add standard fields** adds the ones not yet listed above your other fields, and **Restore standard order** moves them back to the top in the Directory card's original order. Pages whose list has none of these fields look exactly as before.
- **Your own Directory list columns** — in list view a **Columns** button lets each reader hide, show and reorder the columns (Name always first, chat always last) so they don't have to scroll sideways. The choice is saved per reader in the browser, has its own **Reset to default**, and also clears with the Preferences panel's Reset to Defaults. It works on top of the admin's field list: columns the admin hasn't made available don't appear, and columns added later join the end. The Excel/CSV download is unchanged.
- **Separate order for the profile card** — **Order the profile card separately** (under the field list) gives the org chart's pop-up profile card its own field order, with ▲ / ▼ buttons. Off by default; unticking it returns the card to the main order. Property pane text now explains that the profile card is the pop-up opened by clicking a person.
- **Reader preferences for card fields** — the Preferences panel has a switch for each configured field and a **Reset to Defaults** button.
- **Top-Level User saved from the setup form** — when an editor picks the root in the org chart's first-run form, it is stored in the web part settings (edit mode only). Turning on Use Demo Data, or loading a part that already has it on, fills in the sample CEO when the field is empty.

### Changed
- A standard field (email, phone, department, office) that is in the field list now follows that entry's checkboxes. If an existing page listed one with **Show in Directory** unticked, the fixed version used to appear on the Directory cards anyway; it is now hidden there. The profile card likewise shows listed email, phones and office only according to their **Show on profile card** box.
- The Directory search now also matches office, phone numbers, username, and the values of the configured fields; the org chart search matches office and phone.
- The Org Chart profile card shows built-in fields it doesn't already display, and follows the configured order.
- The cached directory is now kept per signed-in user and per data source, so people sharing a browser profile never see each other's data, and Search data is not reused after Graph consent is granted.
- Directory presence polling pauses while the browser tab is hidden. Org chart photos load lazily, so Expand All no longer requests every photo at once.
- Faster large-tenant loads: batched presence lookups, parallel unlicensed-user lookups, a shared name collator, and an iterative report count.
- The org chart search dropdown says how many more people match when it is capped; presence dots in the tree have a text alternative; Large Directory cards fit phone-width screens.

### Fixed
- Turning on Use Demo Data while a real Top-Level User was saved showed a "user not found" error; the org chart now shows the sample CEO instead and keeps your saved value for when demo is turned off.
- Refreshing the data while presence was loading could write stale results into the new data, and the manager and direct-report fields went blank during a refresh.
- A saved web part with more than 20 configured fields rendered all of them.
- Open property pane fields now clean up their timers when the web part is removed.
- Hire dates show as a readable date instead of a raw timestamp.
- README: PDF export opens the print dialog (not a download); `Presence.Read.All` is optional; Search-mode limitations are listed.

---

## [1.5.2] — 2026-11-05

### Fixed
- **Collapsed property pane groups could not be opened** — in 1.5.1, Branding, Custom Attributes, External People, User Filters, Org Chart, Org Chart Features, Directory, and Demo showed as plain headings with no way to expand them. The pane now uses accordion groups, so each one has an expand arrow.
- **Property pane groups no longer snap shut on their own** — the pane was being rebuilt every time the chart re-rendered, which re-collapsed any group you had opened. It now refreshes only when the External People status actually changes.
- **Data Source note no longer shares a field name with the Data Source picker** — an internal duplicate that could confuse the pane's re-rendering.

---

## [1.5.1] — 2026-10-30

### Changed
- **Simpler property pane** — only the essentials are open when you first edit the web part: **General** (Default View, Top-Level User, Data Source) and **Visual Style** (theme, layout, default zoom, font size). Branding, Custom Attributes, External People, User Filters, Org Chart, Org Chart Features, Directory, and Demo are collapsed until you open them. Top-Level User moved up from Org Chart, Data Source from its own group into General, and Default Zoom into Visual Style. No saved settings are affected.
- **First / Last name switch moved next to the A–Z bar** — the Directory's alphabet filter now has a small First Name / Last Name button at the right end of the bar instead of a dropdown in the ⚙ preferences panel. Last Name also sorts the list by last name, so the switch is visible even with All selected. Your previous choice is kept.
- **Top Down is now the default org chart layout** — the layout picker and property pane list Top Down, Drill-Down, then Left to Right, and new web parts open in Top Down. Existing pages keep the layout they already saved.
- **Top Down no longer opens blank** — a fixed default zoom now opens on the top-level card instead of the middle of a large tree, the chart falls back to its automatic view if a saved position leaves no cards in view, filters that match nobody still show the top-level card, and **Collapse All** now re-centers on the top-level card instead of leaving it off-screen.
- **Steadier org chart toolbar** — switching between Top Down and Drill-Down no longer shifts the buttons beside the layout picker; Expand All and Collapse All now sit at the right end of the toolbar, next to the zoom controls, and only appear in the tree layouts. In a narrower web part they show just their icons (names stay in the tooltips) so the toolbar fits on one row.
- **Publisher details** — the package's developer information now reads Vivity, Inc. and links to the Smart Org Chart product page, privacy policy, and terms of use on sharepointsmartsolutions.com, so they show in the SharePoint app catalog. The LICENSE copyright line and README now credit Vivity, Inc., and the README gains About and Disclaimer sections. The MIT license is unchanged.

---

## [1.5.0] — 2026-10-21

### Added
- **External People** — show people who are not in the Microsoft 365 directory (contractors, partners, open positions) on the org chart. Add them from a **CSV file** saved in a document library on the site (columns `Name`, `JobTitle`, `Email`, `ManagerEmail` — comma, semicolon, or tab separated; save from Excel as CSV UTF-8), with an inline **+ Add person** editor in the property pane, or both. Saved people collapse to just their name in the pane, so a long list stays compact. Each person is placed under whoever has their manager email — a directory user, or another external person by their email — so contractor teams can have their own structure. They also appear in the Employee Directory, search, headcounts, and exports with an optional **External** badge (**Show "External" badge**, on by default). The property pane shows how many people were read from the file, any missing columns, and a warning for anyone whose manager email matches no one. External people have no photo, presence, or Chat/Email actions.
- **Fit entire chart** button and an editable zoom percentage in the org chart toolbar.

### Changed
- **Map-like org chart navigation** — the Top Down and Left to Right layouts now sit on a map-style canvas instead of a scrolling container. The previous scroll-and-zoom view couldn't cope with wide org charts: zoom stopped at 25%, so a wide tree never fit on screen, panning meant hunting with scrollbars, and every zoom step re-rendered every card. Now you can zoom anywhere from 1% to 150%, zoom with the mouse wheel around the pointer, and drag to pan in any direction; expanding a branch keeps your current view, and each tree layout remembers where you left it — switching views or reloading the page puts you back at the same spot and zoom (a view you never moved opens as described next). A small organization opens fitted to the web part; a large one opens at a readable 60% looking at the root — top-center in Top Down, top-left in Left to Right — instead of shrinking to an unreadable 1% overview, and **Fit entire chart** is one click away. On touch devices, tap **Explore chart** to pan with one finger and pinch to zoom, then **Done** (or Escape) to return to normal page scrolling.
- **Default Org Chart Zoom** now accepts Auto-fit or any whole percentage from 1% to 100% instead of a fixed list; existing settings are preserved.

### Fixed
- **Property pane unusable while a person's profile card was open** — when editing the page, opening a profile card in the org chart made the web part's property pane impossible to use (focus was pulled back into the card every time you clicked into a pane field). The card no longer holds on to focus, and clicking anywhere outside it — including the property pane — closes it.

---

## [1.4.1] — 2026-10-05

### Added
- **Full-width section support** — the web part can now be placed in a SharePoint full-width section, so the Employee Directory and Org Chart can use the entire width of the page.

### Fixed
- **Employee Directory list view was cut off on the right** — when the list's columns (especially with email, phone, or custom attributes enabled) were wider than the section the web part sits in, the right-hand columns were clipped with no way to reach them. The list now scrolls horizontally within the web part.

---

## [1.4.0] — 2026-09-26

### Added
- **Localization — 30 languages** — the entire interface (labels, buttons, tooltips, error messages, the property pane) is now translated into English, Spanish, French, German, Italian, Portuguese (Brazil & Portugal), Dutch, Swedish, Danish, Norwegian (Bokmål), Finnish, Polish, Czech, Hungarian, Romanian, Ukrainian, Russian, Greek, Chinese (Simplified & Traditional), Japanese, Korean, Arabic, Hebrew, Turkish, Hindi, Thai, Vietnamese, and Indonesian. The displayed language is picked up automatically from each signed-in user's Microsoft 365 display-language setting (or the site's default), the same mechanism SharePoint/Teams/Outlook use — it does not depend on the operating system's language. Any language without a translation falls back to English. Directory data (names, titles, departments) is unaffected — only the web part's own interface text is translated.
- **Customizable view labels** — two new Branding fields, **Employee Directory View Label** and **Org Chart View Label**, let an admin rename either label shown in the header bar (and the view-toggle button's tooltip) instead of using the default (localized) names. Typing `[blank]` in either field hides that label entirely (the header still shows its icon, and the toggle tooltip still names the view for accessibility).
- **Custom chart theme** — a fifth **Chart Theme** option, **Custom**, lets an admin pick any accent color for the Directory and Org Chart instead of choosing from the four built-in palettes. The property pane shows a color swatch, a hex input, and R/G/B number inputs, plus a live contrast check that warns when text would be hard to read on the chosen color; text drawn on or from the accent color automatically switches to a readable shade.
- **Custom Attributes** — a new **Custom Attributes** group in the property pane lets an admin surface up to 10 additional Entra ID fields (e.g. `employeeId`, `companyName`, `city`, or `extensionAttribute1`–`15` for on-premises AD attributes like cost center or building) in the Employee Directory and/or the Org Chart's profile card, each with its own display label. Requires the Graph API data source — SharePoint Search has no generic way to read these fields.
- **Total headcount** — in addition to the existing direct-report count, cards in the Org Chart and the profile popup now also show the total number of people below that person at every level (e.g. "8 direct reports · 33 total"), computed instantly with no extra loading.
- **Refresh data button** — a new header-bar button manually reloads data from Microsoft Graph or SharePoint Search, bypassing the local cache (see below). Its tooltip shows when the data was last loaded.
- **Local data caching** — downloaded user and org data is now cached locally for up to 4 hours (in addition to the existing in-memory cache), so reopening or reloading the page no longer re-downloads the whole directory every time. Admin filter changes (excluded accounts, hidden guests/disabled accounts, etc.) now re-apply to the cached data instantly instead of triggering a fresh download.
- **Keyboard navigation in the org chart tree** — Arrow Up/Down/Left/Right and Home/End now move between cards in the Top Down and Left to Right layouts, with a visible focus ring; the search results dropdown supports Arrow Up/Down and Enter.

### Changed
- **Employee Directory cards resize to fit their content** — a card with several optional fields enabled (custom attributes, etc.) now grows to show everything instead of being clipped at a fixed height.
- **Admin filter changes no longer re-download the whole directory** — changing a User Filter now re-applies it to already-loaded data in memory; only changing the data source, demo mode, the dotted-line attribute, or which custom attributes are configured triggers a fresh download (needed because those change what's actually requested from Graph).
- **Default Font Size now applies live** — changing the admin's default text scale now updates immediately for any user who hasn't chosen their own font size in Preferences.
- Large internal refactor of the Org Chart component for maintainability (split into focused modules) and performance (memoized rendering, debounced search, batched tree updates) — no user-facing behavior change beyond the fixes below.

### Fixed
- **Custom theme didn't color the header bar** — picking the Custom chart theme and an accent color updated employee cards and the org chart, but the top header bar stayed the default SharePoint blue regardless of the chosen color. The header bar now uses the custom accent (with automatically computed readable text), matching every other themed surface.
- **Top Down layout wasn't centered** — the vertical ("Top Down") tree layout could render flush against the left edge instead of centered under the viewport whenever the loaded tree was narrower than the available width (e.g. right after loading, before expanding further branches).
- **Blurry, oversized "App Title" text in the header bar** — the company-name text next to the logo used a font weight (700) that several fonts render as synthetic/faux-bold, making it look blurry and wider than intended. It now matches the adjacent view-title weight (600) with proper font smoothing.
- **Keyboard users couldn't expand org chart cards** — pressing Enter or Space on a card's Expand or Focus button opened the profile popup instead of activating that button.
- **Large organizations loaded and rendered slowly** — Expand All and photo loading no longer lock up the page while working through a large tree; the SharePoint Search fallback path now batches its per-manager lookups instead of issuing one request per manager; a throttled Microsoft Graph request is now retried with backoff instead of silently falling back to a partial dataset.
- **Two people configured as each other's manager could duplicate nodes** — this cycle is now detected and broken automatically instead of producing repeated cards or infinite loops.
- **PDF/CSV export and match counts could disagree with what was on screen** when a department filter was active.
- **Saved preferences could crash the org chart** if browser storage held an unexpected value (e.g. after a browser profile sync); saved settings are now validated before use.
- **Broken profile photos left a blank tile** instead of falling back to initials.
- A trailing space in the directory search box prevented an otherwise-matching result from appearing.
- Presence lookups that failed due to a missing permission were retried every 60 seconds instead of backing off.
- The property pane's color picker and "max employees per page" slider could lose focus or stop responding while being dragged, because every change was rebuilding the field's inputs from scratch.
- Various accessibility fixes: the org chart tree now exposes proper `tree`/`treeitem` roles, the profile popup traps focus and returns it to the card that opened it, and several controls that were invisible or unreachable by keyboard now have visible focus states.

### Removed
- **Headcount from the Employee Directory** — the "Manages N (M total)" line on directory cards and the "Reports" column in the list view have been removed. Headcount is still shown in the Org Chart (node cards, drill-down view, and the profile popup).

---

## [1.3.0] — 2026-07-14

### Added
- **Demo Data auto-fills the top-level user** — turning on **Use Demo Data** in the property pane now fills in **Top-Level User** with the sample CEO automatically when the field is empty, so the demo works immediately with no typing required. An admin-configured value is never overwritten.

### Changed
- **Admin property pane changes now apply immediately** — switching the default org chart layout, default zoom, or any "Org Chart Features" toggle (Find Me, layout toggle, stats bar, department filter, user type filter) in the property pane now takes effect live. Previously some of these required a page reload, and turning a filter or layout toggle off could leave a user stuck with a persisted filter and no control to clear it — turning a toggle off now also resets its state.
- **Faster loading for large organizations on the SharePoint Search data source** — the fallback lookup that supplements unlicensed users' direct reports now issues requests to Microsoft Graph in parallel instead of one at a time, cutting initial load time significantly for tenants with many managers.
- **Faster Expand All and Employee Directory photo loading** — profile photos in the Employee Directory now batch into the UI instead of triggering a re-render per photo, and Org Chart's Expand All injects each newly loaded batch of the tree in a single pass instead of re-cloning the whole tree per node.
- **Keyboard accessibility** — Escape now closes the org chart's layout, department, and user-type filter popups (previously only the person profile card responded to Escape). The profile card is also now exposed as an accessible dialog, with focus moved to its close button when it opens.

### Fixed
- **Org chart could hang on self-managed or circular manager relationships** — an Azure AD account that is its own manager (common for CEOs) or a short manager cycle (A → B → A) could make the org chart render a user as their own descendant, and "Expand All" would loop indefinitely instead of completing. Both cases are now detected and handled safely.
- **Hiding a manager silently deleted their entire reporting branch** — when a User Filter (excluded pattern, hidden job title/department, etc.) hid a manager, everyone who reported to them disappeared from the org chart instead of just the directory. Their reports are now re-linked to the next visible manager above them, so the chart's structure is preserved.
- **Zoom "Reset" ignored the admin-configured default zoom** — the reset button always returned to 100% even when the property pane specified a different default (e.g. 75%). It now returns to whichever default the admin has configured.
- **Unnecessary `?socFocus` URL parameter on every page view** — simply opening the org chart at its default position wrote a focus parameter into the page URL and browser storage, which could also collide between two web part instances on the same page. The parameter now only appears once a user actually navigates away from the default view, and clears again when they return to it.
- **Presence lookups retried a failing permission every 60 seconds** — if the `Presence.Read.All` permission had not been approved, the web part kept retrying the failing Microsoft Graph call every minute indefinitely. It now backs off for 15 minutes after a failure before retrying.

### Removed
- **Unused PNG and vCard export code** — the underlying PNG image export and vCard download functions (already inaccessible from the UI since earlier releases) have been removed, along with the `html2canvas` dependency this dropped from the shipped bundle.

---

## [1.2.1] — 2026-06-16

### Changed
- **Export PDF moved to org chart toolbar** — the PDF export button is now in the org chart toolbar (where the PNG button was), keeping export controls alongside the chart rather than in the header bar.
- **Employee Directory photo sizes increased** — profile photos in the card view are now 80 px (up from 64 px) and in the list view 52 px (up from 40 px). Initials avatars and presence dots scale proportionally.

### Fixed
- **Department filter blanked the entire chart** — when a department filter was applied, the root node (e.g. CEO) was hidden because they were not in the selected department, causing the whole tree to disappear. Ancestor nodes are now kept visible when any of their descendants match the active filter.
- **Connector lines not updated after filtering** — horizontal connector bars between levels retained stale positions after a department, member, or guest filter was changed, or after the zoom level or layout was switched. `_fixConnectorLines` now runs whenever any of these values change.
- **Full-width horizontal connector flash** — the horizontal connector bar between tree levels briefly appeared full-width before JavaScript recalculated its span. The CSS default is now zero-width so there is no visible flash on initial render.

### Removed
- **Header-level PDF download button** — the Download (↓) button that appeared in the header bar next to the Settings gear has been removed. PDF export for the org chart is now available directly in the org chart toolbar.
- **Profile card action buttons simplified** — the Meet (schedule meeting), vCard (download contact), Copy Link, and Call buttons have been removed from the person profile card popup. The remaining actions are Chat in Teams, Email, and Focus.

---

## [1.2.0] — 2026-06-07

### Added
- **Export Employee Directory to CSV** — new Export button in the directory toolbar downloads the current filtered list as a UTF-8 CSV file (Excel-compatible). Exported columns match the user's visible field preferences (name, title, department, office, email, phone).
- **"View from person…" root picker** — a new search field in the org chart toolbar lets any user temporarily re-root the chart at any person in the organization. A cancel button resets back to the admin-configured root.
- **Configurable default org chart zoom** — new admin property pane setting (Default Org Chart Zoom). Options: Auto-fit (default), 50%, 75%, 100%, 125%, 150%. When a fixed zoom is set, the auto-fit behavior is suppressed.
- **Configurable font size** — text scale can now be set both by the admin (Default Font Size, in the property pane Visual Style group) and by each user (Font Size, in the Settings panel). Options range from 75% to 175%.
- **Demo dataset picker in Settings panel** — when Demo Data is enabled, the 150 / 500 / 1,000 person dataset size buttons are now accessible from the Settings panel (gear icon) instead of a banner below the header.

### Changed
- **Demo Data moved to its own property pane group** — the Use Demo Data toggle has moved from the General group to a dedicated Demo group at the bottom of the property pane.
- **Layout names standardized** — the three org chart layouts are now named *Drill-Down*, *Top Down*, and *Left to Right* consistently across the toolbar, layout picker, and property pane.
- **Page size control improved** — the Max employees per page slider in the property pane now includes a companion number input for precise values, in addition to the drag slider.
- **Statistics based on all users** — the stats bar (Total, Members, Guests, Depts) now reflects all visible users in the directory rather than being derived by walking the currently-loaded tree nodes.
- **Zoom level not persisted** — the org chart zoom level is no longer saved to the browser session. Each visit starts at the admin-configured zoom or auto-fit.

### Removed
- **"Avg span" removed from stats bar** — the average reporting span figure has been removed. The stats bar now shows Total, Members, Guests, and Depts.
- **Demo data banner removed** — the banner that appeared below the header in demo mode has been removed; dataset size controls are now in the Settings panel.

---

## [1.1.0] — 2026-06-02

### Changed
- **Zoom minimum lowered to 25%** — the org chart can now be zoomed out to 25% (previously 40%), giving more room to view large hierarchies.
- **Expand All now auto-fits zoom** — after expanding the full organization tree, the view automatically zooms to fit the newly loaded content.
- **Connector lines end at card edges** — the horizontal connector bar in the vertical tree now ends at the center of the leftmost and rightmost cards in each row, rather than extending to the full sub-tree width.
- **Large tree horizontal scrolling fixed** — the full tree is now accessible by scrolling left and right after Expand All, including nodes at the far left and right of wide org charts.

### Removed
- **Export to PNG** — the PNG image export button has been removed from the header bar. PDF export remains available.

---

## [1.0.1] — 2026-05-30

### Added
- **Room account exclusion by pattern** — new *Exclude room accounts by pattern* field in the property pane. Comma-separated patterns (e.g. `conf-, room-, mrm@`) hide matching mailboxes from all views regardless of their account-enabled status, covering room mailboxes that have sign-in enabled as well as disabled ones.
- **Office location on org chart cards** — the office/location field now appears on node cards in the tree and drill-down views when enabled in User Preferences.
- **Configurable data source** — choose between Graph API (live, no indexing delay), SharePoint Search (legacy), or Auto (Graph with SP Search fallback).
- **List view in Employee Directory** — toggle between card grid and compact single-row list view.
- **Admin user filters** — property pane options to hide Azure AD guest accounts, hide disabled accounts, restrict to tenant domain, and exclude accounts by name pattern.

### Changed
- **Consistent accent color** — card borders, avatar backgrounds, job title text, and org chart connector lines now all follow the SharePoint site's color theme instead of using per-department hashed colors.
- **Expand All loads the complete org** — clicking Expand All in tree modes now performs a full BFS load from Microsoft Graph, fetching every level of the hierarchy rather than only expanding the pre-loaded nodes.
- **Horizontal tree layout** — the left-right tree now uses the same recursive layout as the top-down tree: each manager's reports appear in a column to their right, expanding outward as branches are opened.
- **Direct report count** — the badge on the expand button always shows a person's own direct report count; it no longer changes as deeper nodes are expanded.
- **Hide disabled accounts and hide guest accounts** now default to **On** for new web part instances.
- **Profile photo sizes increased** for clearer display at larger card sizes.
- Long job titles now wrap to two lines on org chart cards instead of truncating.

### Fixed
- `hideDisabledAccounts` and `hideGuestUsers` filters were not being applied when the Graph API data source was active.
- Horizontal and vertical tree layouts now maintain strict level alignment — all nodes at the same org depth appear in the same row/column.

### Removed
- Multi-column wrapping for managers with 8+ direct reports has been removed. All direct reports now appear in a single row (vertical) or column (horizontal), consistent with a traditional org chart layout.

---

## [1.0.0] — 2025-12-01

### Added
- Initial release.
- Employee Directory with A–Z filter, real-time search, paginated card grid, three card sizes, and per-user field visibility toggles.
- Org Chart with drill-down, vertical tree, and horizontal tree layouts.
- Person profile card with presence status, manager chain, and action buttons (Chat, Email, Call, Focus).
- Org chart toolbar: search, Find Me, layout picker, stats bar, department filter, user type filter, zoom controls.
- Four themes: Modern, Minimal, Corporate, Dark.
- PDF and PNG export.
- Demo mode with 150 / 500 / 1,000 person mock datasets.
- User preferences panel persisted to `localStorage`.
- Graph API and SharePoint Search data sources with automatic fallback.
- CI release workflow producing `smart-org-chart.sppkg`.
