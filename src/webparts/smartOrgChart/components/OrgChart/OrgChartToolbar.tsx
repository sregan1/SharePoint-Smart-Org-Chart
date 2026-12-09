import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { IGraphUser } from '../../../../services/GraphService';
import { getInitials } from '../personUtils';
import { IFilterCounts } from './orgTreeUtils';
import { CHART_LAYOUTS, ChartLayout } from './chartPersistence';
import { OrgChartTheme, getThemeTokens } from './orgTheme';
import { FilterPanel, UserFilterKey } from './ChartControls';
import { MIN_ZOOM, MAX_ZOOM } from './TreeCanvas';
import { formatString } from '../localeUtils';
import * as strings from 'SmartOrgChartWebPartStrings';
import styles from './OrgChart.module.scss';

const LAYOUT_ICON: Record<ChartLayout, string> = {
  drill:      'Org',
  vertical:   'Down',
  horizontal: 'Forward',
};

const LAYOUT_TITLE: Record<ChartLayout, string> = {
  drill:      strings.Chart_Layout_Drill,
  vertical:   strings.Chart_Layout_Vertical,
  horizontal: strings.Chart_Layout_Horizontal,
};

export interface IOrgChartToolbarProps {
  theme: OrgChartTheme;
  accentColor?: string;
  isDrillMode: boolean;

  // Search (combobox + listbox)
  searchRef: React.RefObject<HTMLDivElement>;
  /** Unique prefix for listbox/option ids */
  idPrefix: string;
  searchQuery: string;
  appliedQuery: string;
  matchCount: number;
  searchResults: IGraphUser[];
  /** How many more people match than the dropdown lists (0 = it shows them all) */
  searchMoreCount?: number;
  showSearchResults: boolean;
  searchActiveIndex: number;
  onSearchChange: (e?: React.ChangeEvent<HTMLInputElement>, value?: string) => void;
  onSearchFocus: () => void;
  onSearchKeyDown: (e: React.KeyboardEvent<HTMLInputElement>) => void;
  onSearchEnter: (value?: string) => void;
  onSearchEscape: () => void;
  onSelectSearchResult: (user: IGraphUser) => void;

  // Expand / collapse and progress
  isExpandingAll: boolean;
  isRefocusing: boolean;
  onExpandAll: () => void;
  onCollapseAll: () => void;

  showFindMe: boolean;
  onFindMe: () => void;

  enableLayoutToggle: boolean;
  chartLayout: ChartLayout;
  showLayoutPicker: boolean;
  onToggleLayoutPicker: () => void;
  onSelectLayout: (layout: ChartLayout) => void;

  enableStats: boolean;
  showStats: boolean;
  onToggleStats: () => void;

  enableDeptFilter: boolean;
  uniqueDepts: Map<string, number>;
  filterDepartments: Set<string>;
  showDeptFilter: boolean;
  onToggleDeptFilter: () => void;
  onToggleDept: (dept: string) => void;
  onClearDeptFilter: () => void;

  enableUserFilter: boolean;
  filterMembers: boolean;
  filterGuests: boolean;
  filterDisabled: boolean;
  treeCounts: IFilterCounts;
  showFilters: boolean;
  onToggleUserFilterPanel: () => void;
  onToggleUserFilter: (key: UserFilterKey) => void;

  onExportPdf?: () => void;   // omitted where the print-based PDF export isn't available
  onExportCsv?: () => void;   // omitted when the admin hides CSV downloads
  onExportPng?: () => void;   // omitted when the admin hides image downloads
  onExportSvg?: () => void;

  rootPickerRef: React.RefObject<HTMLDivElement>;
  runtimeRootUser: IGraphUser | null;
  rootPickerQuery: string;
  rootPickerResults: IGraphUser[];
  onRootPickerChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  onRootPickerSelect: (user: IGraphUser) => void;
  onResetRoot: () => void;

  zoomLevel: number;
  onZoomFit: () => void;
  onZoomChange: (zoom: number) => void;
  onZoomOut: () => void;
  onZoomIn: () => void;
  onZoomReset: () => void;
}

const preventMouseFocus = (e: React.MouseEvent): void => { e.preventDefault(); };

interface IDownloadItem { key: string; icon: string; label: string; onClick?: () => void; }

/** A single toolbar button that opens a menu of the available download formats (hidden when none are allowed). */
const DownloadMenu: React.FC<{ items: IDownloadItem[] }> = ({ items }) => {
  const [open, setOpen] = React.useState(false);
  const wrapRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    if (!open) return undefined;
    const onDown = (e: MouseEvent): void => {
      if (wrapRef.current && !wrapRef.current.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [open]);

  const available = items.filter(i => !!i.onClick);
  if (available.length === 0) return null;
  const onKeyDown = (e: React.KeyboardEvent): void => {
    if (e.key === 'Escape' && open) {
      e.stopPropagation();
      setOpen(false);
      wrapRef.current?.querySelector<HTMLButtonElement>('button[aria-haspopup]')?.focus();
    } else if (open && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
      e.preventDefault();
      const btns = Array.from(wrapRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]') || []);
      const i = btns.indexOf(document.activeElement as HTMLButtonElement);
      const next = e.key === 'ArrowDown' ? (i + 1) % btns.length : (i - 1 + btns.length) % btns.length;
      btns[next]?.focus();
    }
  };
  return (
    <div className={styles.downloadWrap} ref={wrapRef} onKeyDown={onKeyDown}>
      <button
        className={`${styles.iconToolBtn} ${open ? styles.iconToolBtnActive : ''}`}
        onClick={() => setOpen(o => !o)}
        title={strings.Chart_DownloadMenuTitle}
        aria-label={strings.Chart_DownloadMenuTitle}
        aria-haspopup="menu"
        aria-expanded={open}
      >
        <Icon iconName="Download" />
      </button>
      {open && (
        <div className={styles.downloadMenu} role="menu" aria-label={strings.Chart_DownloadMenuTitle}>
          {available.map((it, idx) => (
            <button
              key={it.key}
              role="menuitem"
              className={styles.downloadItem}
              title={it.label}
              autoFocus={idx === 0}
              onClick={() => { setOpen(false); it.onClick?.(); }}
            >
              <Icon iconName={it.icon} aria-hidden="true" />
              <span>{it.label}</span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
};

export const OrgChartToolbar: React.FC<IOrgChartToolbarProps> = (p) => {
  const [zoomDraft, setZoomDraft] = React.useState<string | null>(null);
  const commitZoom = (): void => {
    if (zoomDraft !== null && zoomDraft.trim() !== '') {
      const value = Number(zoomDraft);
      if (Number.isFinite(value)) p.onZoomChange(Math.max(MIN_ZOOM * 100, Math.min(MAX_ZOOM * 100, value)) / 100);
    }
    setZoomDraft(null);
  };
  const t = getThemeTokens(p.theme, p.accentColor);
  const { isDrillMode, appliedQuery, matchCount, searchResults, searchActiveIndex } = p;
  const listOpen  = p.showSearchResults && searchResults.length > 0;
  const listboxId = `${p.idPrefix}-results`;
  const optionId  = (i: number): string => `${p.idPrefix}-opt-${i}`;
  const activeIdx = listOpen && searchActiveIndex < searchResults.length ? searchActiveIndex : -1;
  const activeFilters = (!p.filterMembers ? 1 : 0) + (!p.filterGuests ? 1 : 0) + (!p.filterDisabled ? 1 : 0);
  const deptCount = p.filterDepartments.size;
  const isBusy = p.isRefocusing || p.isExpandingAll;

  return (
    <div className={styles.chartToolbar}>

      {/* Search with results dropdown */}
      <div className={styles.searchWrapper} ref={p.searchRef}>
        <SearchBox
          placeholder={strings.Chart_SearchPlaceholder}
          ariaLabel={strings.Chart_SearchAria}
          value={p.searchQuery}
          onChange={p.onSearchChange}
          onFocus={p.onSearchFocus}
          onKeyDown={p.onSearchKeyDown}
          onSearch={p.onSearchEnter}
          onEscape={p.onSearchEscape}
          className={styles.chartSearch}
          aria-autocomplete="list"
          aria-controls={listOpen ? listboxId : undefined}
          aria-activedescendant={activeIdx >= 0 ? optionId(activeIdx) : undefined}
          underlined
        />
        {appliedQuery && !listOpen && !isDrillMode && (
          <span className={styles.chartSearchHit} role="status">
            {matchCount} {matchCount === 1 ? strings.Chart_MatchSingular : strings.Chart_MatchPlural}
          </span>
        )}
        {listOpen && (
          <div className={styles.searchResults} role="listbox" id={listboxId} aria-label={strings.Chart_ResultsListAria}>
            {searchResults.map((u, i) => (
              <div
                key={u.id}
                id={optionId(i)}
                role="option"
                aria-selected={i === activeIdx}
                className={`${styles.searchResult} ${i === activeIdx ? styles.searchResultActive : ''}`}
                onMouseDown={preventMouseFocus}
                onClick={() => p.onSelectSearchResult(u)}
              >
                <span className={styles.searchResultInitials} style={{ background: t.accent, color: t.onAccent }}>
                  {getInitials(u.displayName)}
                </span>
                <span className={styles.searchResultInfo}>
                  <span className={styles.searchResultName}>{u.displayName}</span>
                  <span className={styles.searchResultMeta}>{[u.jobTitle, u.department].filter(Boolean).join(' · ')}</span>
                </span>
              </div>
            ))}
            {!!p.searchMoreCount && p.searchMoreCount > 0 && (
              // Not selectable — a disabled option, so it is still a valid child of the listbox
              <div role="option" aria-disabled="true" aria-selected="false" className={styles.searchResultMore}>
                {formatString(strings.Chart_SearchMoreResults, { count: p.searchMoreCount })}
              </div>
            )}
          </div>
        )}
      </div>

      {/* Inline progress for re-rooting / Expand All (the chart stays on screen) */}
      {isBusy && (
        <span className={styles.refocusIndicator}>
          <Spinner size={SpinnerSize.xSmall} ariaLive="polite" label={p.isExpandingAll ? strings.Chart_Expanding : strings.Chart_Loading} labelPosition="right" />
        </span>
      )}

      {/* Find Me */}
      {p.showFindMe && (
        <button
          className={styles.iconToolBtn}
          onClick={p.onFindMe}
          title={strings.Chart_FindMeTitle}
          aria-label={strings.Chart_FindMeTitle}
        >
          <Icon iconName="Contact" />
        </button>
      )}

      {/* Layout picker */}
      {p.enableLayoutToggle && (
        <div className={styles.toolbarPopupAnchor}>
          <button
            className={`${styles.chartActionBtn} ${p.showLayoutPicker ? styles.iconToolBtnActive : ''}`}
            onClick={p.onToggleLayoutPicker}
            title={strings.Chart_ViewLayoutTitle}
            aria-haspopup="true"
            aria-expanded={p.showLayoutPicker}
          >
            <Icon iconName="ViewAll" />
            <span>{strings.Chart_ViewLayoutButton}</span>
          </button>
          {p.showLayoutPicker && (
            <div className={styles.filterPanel} style={{ minWidth: 210 }} role="group" aria-label={strings.Chart_ViewLayoutPanelTitle}>
              <div className={styles.filterPanelTitle}>{strings.Chart_ViewLayoutPanelTitle}</div>
              {CHART_LAYOUTS.map(layout => {
                const selected = p.chartLayout === layout;
                return (
                  <button
                    key={layout}
                    className={styles.filterItem}
                    aria-pressed={selected}
                    style={{
                      border: 'none',
                      background: selected ? t.selectedBg : 'transparent',
                      cursor: 'pointer',
                      width: '100%',
                      textAlign: 'left',
                      display: 'flex',
                      alignItems: 'center',
                      gap: 8,
                      padding: '8px 10px',
                      borderRadius: 4,
                      fontWeight: selected ? 600 : 400,
                      color: selected ? t.selectedText : 'inherit',
                    }}
                    onClick={() => p.onSelectLayout(layout)}
                  >
                    <Icon iconName={LAYOUT_ICON[layout]} />
                    <span style={{ flex: 1 }}>{LAYOUT_TITLE[layout]}</span>
                    {selected && <Icon iconName="CheckMark" />}
                  </button>
                );
              })}
            </div>
          )}
        </div>
      )}

      {/* Stats toggle */}
      {p.enableStats && (
        <button
          className={`${styles.iconToolBtn} ${p.showStats ? styles.iconToolBtnActive : ''}`}
          onClick={p.onToggleStats}
          title={strings.Chart_StatsSummaryTitle}
          aria-label={strings.Chart_StatsSummaryTitle}
          aria-pressed={p.showStats}
        >
          <Icon iconName="BarChartVertical" />
        </button>
      )}

      {/* Dept filter button */}
      {p.enableDeptFilter && <div className={styles.toolbarPopupAnchor}>
        <button
          className={`${styles.iconToolBtn} ${deptCount > 0 ? styles.iconToolBtnActive : ''}`}
          onClick={p.onToggleDeptFilter}
          title={strings.Chart_FilterByDepartmentTitle}
          aria-label={deptCount > 0 ? formatString(strings.Chart_FilterByDepartmentWithCountAria, { count: deptCount }) : strings.Chart_FilterByDepartmentTitle}
          aria-haspopup="true"
          aria-expanded={p.showDeptFilter}
        >
          <Icon iconName="DeveloperTools" />
          {deptCount > 0 && <span className={styles.toolBtnBadge}>{deptCount}</span>}
        </button>
        {p.showDeptFilter && (
          <div className={styles.filterPanel} style={{ minWidth: 220 }} role="group" aria-label={strings.Chart_FilterByDepartmentPanelTitle}>
            <div className={styles.filterPanelTitle}>{strings.Chart_FilterByDepartmentPanelTitle}</div>
            {Array.from(p.uniqueDepts.entries()).sort((a, b) => a[0].localeCompare(b[0])).map(([dept, count]) => (
              <label key={dept} className={styles.filterItem}>
                <input
                  type="checkbox"
                  className={styles.filterCheckbox}
                  checked={p.filterDepartments.has(dept)}
                  onChange={() => p.onToggleDept(dept)}
                />
                <span className={styles.filterLabel}>{dept}</span>
                <span className={styles.filterCount}>{count}</span>
              </label>
            ))}
            {deptCount > 0 && (
              <button
                className={styles.filterItem}
                style={{ border: 'none', background: 'none', cursor: 'pointer', color: t.linkText, fontWeight: 600, fontSize: 12 }}
                onClick={p.onClearDeptFilter}
              >
                {strings.Chart_ClearAllFilters}
              </button>
            )}
          </div>
        )}
      </div>}

      {/* Filter button */}
      {p.enableUserFilter && (
        <div className={styles.toolbarPopupAnchor}>
          <button
            className={`${styles.iconToolBtn} ${activeFilters > 0 ? styles.iconToolBtnActive : ''}`}
            onClick={p.onToggleUserFilterPanel}
            title={strings.Chart_FilterUserTypesTitle}
            aria-label={strings.Chart_FilterUserTypesTitle}
            aria-haspopup="true"
            aria-expanded={p.showFilters}
          >
            <Icon iconName="Filter" />
            {activeFilters > 0 && <span className={styles.toolBtnBadge}>{activeFilters}</span>}
          </button>
          {p.showFilters && (
            <FilterPanel
              filterMembers={p.filterMembers}
              filterGuests={p.filterGuests}
              filterDisabled={p.filterDisabled}
              counts={p.treeCounts}
              onToggle={p.onToggleUserFilter}
            />
          )}
        </div>
      )}

      {/* One Download button; the format is chosen from its menu */}
      <DownloadMenu
        items={[
          { key: 'pdf', icon: 'PDF', label: strings.Chart_DownloadPdfTitle, onClick: p.onExportPdf },
          { key: 'csv', icon: 'ExcelDocument', label: strings.Chart_DownloadCsvTitle, onClick: p.onExportCsv },
          { key: 'png', icon: 'Photo2', label: strings.Chart_DownloadPngTitle, onClick: p.onExportPng },
          { key: 'svg', icon: 'SVGLogo', label: strings.Chart_DownloadSvgTitle, onClick: p.onExportSvg }
        ]}
      />

      {/* Root picker — "View from person…" */}
      <div className={styles.rootPickerWrapper} ref={p.rootPickerRef}>
        {p.runtimeRootUser ? (
          <div className={styles.rootPickerActive}>
            <Icon iconName="Org" className={styles.rootPickerIcon} />
            <span className={styles.rootPickerActiveName}>{p.runtimeRootUser.displayName}</span>
            <button
              className={styles.rootPickerReset}
              onClick={p.onResetRoot}
              title={strings.Chart_ResetRootTitle}
              aria-label={strings.Chart_ResetRootTitle}
            >
              <Icon iconName="Cancel" />
            </button>
          </div>
        ) : (
          <>
            <div className={styles.rootPickerInputWrap}>
              <Icon iconName="Org" className={styles.rootPickerIcon} />
              <input
                type="text"
                className={styles.rootPickerInput}
                placeholder={strings.Chart_ViewFromPersonPlaceholder}
                aria-label={strings.Chart_ViewFromPersonAria}
                value={p.rootPickerQuery}
                onChange={p.onRootPickerChange}
              />
            </div>
            {p.rootPickerResults.length > 0 && (
              <div className={styles.rootPickerDropdown}>
                {p.rootPickerResults.map(u => (
                  <button
                    key={u.id}
                    className={styles.rootPickerOption}
                    onClick={() => p.onRootPickerSelect(u)}
                  >
                    <span className={styles.rootPickerOptionInitials} style={{ background: t.accent, color: t.onAccent }}>
                      {getInitials(u.displayName)}
                    </span>
                    <span className={styles.rootPickerOptionInfo}>
                      <span className={styles.rootPickerOptionName}>{u.displayName}</span>
                      {u.jobTitle && <span className={styles.rootPickerOptionMeta}>{u.jobTitle}</span>}
                    </span>
                  </button>
                ))}
              </div>
            )}
          </>
        )}
      </div>

      {/* Expand/Collapse and zoom — tree-only controls, grouped at the right end so the
          buttons to their left stay put when switching layouts */}
      {!isDrillMode && (
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginLeft: 'auto' }}>
        <div className={styles.chartActions}>
          <button className={styles.chartActionBtn} onClick={p.onExpandAll} disabled={p.isExpandingAll}
            title={strings.Chart_ExpandAll} aria-label={strings.Chart_ExpandAll}>
            <Icon iconName="ExploreContent" /><span className={styles.chartActionLabel}>{strings.Chart_ExpandAll}</span>
          </button>
          <button className={styles.chartActionBtn} onClick={p.onCollapseAll}
            title={strings.Chart_CollapseAll} aria-label={strings.Chart_CollapseAll}>
            <Icon iconName="CollapseContent" /><span className={styles.chartActionLabel}>{strings.Chart_CollapseAll}</span>
          </button>
        </div>
        <div className={styles.zoomControls}>
          <button className={styles.zoomBtn} onClick={p.onZoomOut} title={strings.Chart_ZoomOutTitle} aria-label={strings.Chart_ZoomOutTitle} disabled={p.zoomLevel <= MIN_ZOOM}>
            <Icon iconName="Remove" />
          </button>
          <input className={styles.zoomInput} type="number" min={MIN_ZOOM * 100} max={MAX_ZOOM * 100} step={1}
            aria-label={strings.Chart_ZoomPercent} value={zoomDraft === null ? Math.round(p.zoomLevel * 100) : zoomDraft}
            onChange={e => setZoomDraft(e.target.value)} onBlur={commitZoom}
            onKeyDown={e => {
              if (e.key === 'Enter') { e.currentTarget.blur(); }
              if (e.key === 'Escape') { setZoomDraft(null); }
            }} /><span className={styles.zoomLabel}>%</span>
          <button className={styles.zoomBtn} onClick={p.onZoomIn} title={strings.Chart_ZoomInTitle} aria-label={strings.Chart_ZoomInTitle} disabled={p.zoomLevel >= MAX_ZOOM}>
            <Icon iconName="Add" />
          </button>
          <button className={styles.zoomBtn} onClick={p.onZoomReset} title={strings.Chart_ZoomResetTitle} aria-label={strings.Chart_ZoomResetTitle}>
            <Icon iconName="Refresh" />
          </button>
          <button className={styles.zoomBtn} onClick={p.onZoomFit} title={strings.Chart_ZoomFit} aria-label={strings.Chart_ZoomFit}>
            <Icon iconName="ZoomToFit" />
          </button>
        </div>
        </div>
      )}
    </div>
  );
};
