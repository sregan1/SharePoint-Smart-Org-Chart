# Screenshots

Place screenshot PNG files here. The user guide references the following files:

| File | What to capture |
|---|---|
| `01-overview.png` | Hero shot — vertical org chart tree (copy of `08-orgchart-vertical.png`) |
| `02-header-bar.png` | Close-up of the header bar (logo, title, action buttons) |
| `03-directory-overview.png` | Employee Directory with alphabet bar, search box, and a full grid of cards |
| `04-directory-alpha-filter.png` | Alphabet bar with one letter selected and the filtered results below |
| `05-directory-card.png` | Close-up of a single employee card |
| `06-orgchart-drill.png` | Drill-down org chart at the root level (CEO + direct reports grid) |
| `07-orgchart-drill-breadcrumb.png` | Drill-down view 2–3 levels deep showing the breadcrumb trail |
| `08-orgchart-vertical.png` | Full vertical tree layout |
| `09-orgchart-toolbar.png` | Org chart toolbar with all buttons visible |
| `10-orgchart-stats.png` | Stats bar open below the toolbar |
| `11-orgchart-deptfilter.png` | Department filter dropdown open |
| `12-person-card.png` | Person profile card popup fully open |
| `13-preferences-panel.png` | User Preferences panel open with all settings visible |
| `14-property-pane.png` | SharePoint property pane open (requires Edit mode) |
| `15-themes.png` | Side-by-side or sequential screenshots of all four themes |

## Automated capture (preferred)

Every screenshot except the property pane is generated from the real web part running on demo data:

```
npm run demo:screenshots              # regenerate everything
npm run demo:screenshots -- 04 13     # regenerate only files starting with 04 or 13
```

## Manual capture

1. Open the web part in SharePoint (production or the SharePoint workbench with demo data enabled).
2. Use the Windows Snipping Tool (`Win + Shift + S`), browser DevTools device emulation, or any screenshot utility.
3. Recommended width: **1280 px** for full-width shots, **640 px** for panel/card close-ups.
4. Save files as PNG with the exact filenames listed above.
