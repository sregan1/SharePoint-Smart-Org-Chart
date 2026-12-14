import * as React from 'react';
import { IconButton } from '@fluentui/react/lib/Button';
import { Icon } from '@fluentui/react/lib/Icon';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { GraphService, ICustomAttributeConfig, IExternalPersonConfig, IUserFilterOptions, isBuiltInCardField } from '../../../services/GraphService';
import { IAdoptedStandardFields, getAdoptedStandardFields, getListedGraphFields } from './cardFields';
import { MockGraphService, MockCompanySize, DEMO_EXTERNAL_CSV_URL, DEMO_EXTERNAL_CSV_TEXT } from '../../../services/MockGraphService';
import {
  IExternalCsvResult, loadExternalPeopleFromCsv, parseExternalPeopleCsv, toServerRelativePath,
} from '../../../services/ExternalPeopleCsvService';
import { ISmartOrgChartProps, IUserSettings } from './ISmartOrgChartProps';
import { EmployeeDirectory } from './EmployeeDirectory/EmployeeDirectory';
import { OrgChart } from './OrgChart/OrgChart';
import { SettingsPanel } from './SettingsPanel/SettingsPanel';
import { getAccentCssVars } from './colorUtils';
import { ExternalBadgeContext } from './personUtils';
import { formatString, getEffectiveLocale } from './localeUtils';
import * as strings from 'SmartOrgChartWebPartStrings';
import styles from './SmartOrgChart.module.scss';

// A stable reference for "no configured fields": a fresh [] each render would defeat
// the views' reference-based memoization of the configured-field list
const NO_ATTRIBUTES: ICustomAttributeConfig[] = [];

// Typed literally into the "View Label" property pane fields to force that
// header label to render as empty text, instead of falling back to the
// default (localized) name the way an untouched/empty field does.
const BLANK_LABEL_TOKEN = '[blank]';

/**
 * Resolves an admin-configured view label to what the header should display,
 * and a separate name that's always non-empty for use in tooltips/aria-labels
 * (a blank header label shouldn't make the view-toggle tooltip unreadable).
 */
function resolveViewLabel(raw: string, defaultLabel: string): { display: string; accessible: string } {
  const trimmed = (raw || '').trim();
  if (trimmed.toLowerCase() === BLANK_LABEL_TOKEN) return { display: '', accessible: defaultLabel };
  if (!trimmed) return { display: defaultLabel, accessible: defaultLabel };
  return { display: trimmed, accessible: trimmed };
}

function getViewMeta(directoryLabel: string, orgChartLabel: string): {
  directory: { label: string; icon: string; toggleIcon: string; toggleTitle: string };
  orgchart: { label: string; icon: string; toggleIcon: string; toggleTitle: string };
} {
  const dir = resolveViewLabel(directoryLabel, strings.Header_DirectoryLabel);
  const org = resolveViewLabel(orgChartLabel, strings.Header_OrgChartLabel);
  return {
    directory: { label: dir.display, icon: 'People', toggleIcon: 'Org',  toggleTitle: formatString(strings.Header_SwitchToView, { view: org.accessible }) },
    orgchart:  { label: org.display, icon: 'Org',    toggleIcon: 'People', toggleTitle: formatString(strings.Header_SwitchToView, { view: dir.accessible }) },
  };
}

const LS_KEY      = 'smartOrgChart_userSettings';
const LS_MOCK_KEY = 'smartOrgChart_mockSize';
const LS_VIEW_KEY = 'smartOrgChart_currentView';

// Stored alongside the user settings: true when the user explicitly picked a
// font size. Without it, the admin's Default Font Size applies (and follows
// later changes to that default).
const FONT_OVERRIDE_FLAG = 'fontScaleOverride';

// All SharePoint sites in a tenant share one origin, so bare keys would be
// shared by every web part instance on every page. Scope them by instance ID,
// reading the legacy un-scoped key as a migration fallback.
function scopedKey(base: string, instanceId: string): string {
  return instanceId ? `${base}_${instanceId}` : base;
}

function lsGet(base: string, instanceId: string): string | null {
  try {
    return localStorage.getItem(scopedKey(base, instanceId)) ?? localStorage.getItem(base);
  } catch {
    return null;
  }
}

function lsSet(base: string, instanceId: string, value: string): void {
  try { localStorage.setItem(scopedKey(base, instanceId), value); } catch { /* ignore */ }
}

interface ISmartOrgChartState {
  currentView: 'directory' | 'orgchart';
  isSettingsOpen: boolean;
  graphService: GraphService | null;
  userSettings: IUserSettings;
  mockSize: MockCompanySize;
  serviceGen: number;
  isRefreshing: boolean;
  dataIncomplete: boolean;   // the directory download stopped early — some people are missing
}

interface ILoadedSettings {
  settings: IUserSettings;
  fontScaleOverridden: boolean;
}

function loadUserSettings(defaultFontScale: number, instanceId: string): ILoadedSettings {
  const defaults = buildDefaultSettings(defaultFontScale);
  try {
    const stored = lsGet(LS_KEY, instanceId);
    if (stored) {
      const parsed = JSON.parse(stored) || {};
      // Legacy entries have no flag and always stored fontScale; treat them as
      // an override only when they differ from the current admin default.
      const overridden = typeof parsed.fontScale === 'number' && (
        parsed[FONT_OVERRIDE_FLAG] === true ||
        (parsed[FONT_OVERRIDE_FLAG] === undefined && parsed.fontScale !== defaultFontScale)
      );
      delete parsed[FONT_OVERRIDE_FLAG];
      if (!overridden) delete parsed.fontScale;
      return { settings: { ...defaults, ...parsed }, fontScaleOverridden: overridden };
    }
  } catch {
    // ignore
  }
  return { settings: defaults, fontScaleOverridden: false };
}

function buildDefaultSettings(defaultFontScale = 1): IUserSettings {
  return {
    alphabetFilterField: 'firstName',
    cardSize: 'medium',
    showEmail: true,
    showPhone: true,
    showDepartment: true,
    showOffice: true,
    levelsAbove: 1,
    compactCards: false,
    fontScale: defaultFontScale,
  };
}

function readMockSize(instanceId: string): MockCompanySize {
  const v = lsGet(LS_MOCK_KEY, instanceId);
  if (v === '500')  return 500;
  if (v === '1000') return 1000;
  return 150;
}

// The local workbench / demo harness has no SharePoint to read files from
function isLocalHost(): boolean {
  return window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1';
}

function readCurrentView(fallback: 'directory' | 'orgchart', instanceId: string): 'directory' | 'orgchart' {
  const v = lsGet(LS_VIEW_KEY, instanceId);
  if (v === 'directory' || v === 'orgchart') return v;
  return fallback;
}

function formatLastLoaded(date: Date | null, locale: string): string {
  if (!date) return strings.Header_NotLoadedYet;
  const mins = Math.floor((Date.now() - date.getTime()) / 60000);
  if (mins < 1) return strings.Header_JustNow;
  if (mins < 60) return formatString(strings.Header_MinutesAgo, { mins });
  const hours = Math.floor(mins / 60);
  if (hours < 24) return formatString(strings.Header_HoursAgo, { hours });
  return date.toLocaleString(locale);
}

export class SmartOrgChart extends React.Component<ISmartOrgChartProps, ISmartOrgChartState> {
  private _instanceId: string;
  private _mounted = false;
  // Incremented on every service (re)creation and on unmount; async init work
  // bails out when its request number is no longer current
  private _initRequest = 0;
  private _fontScaleOverridden: boolean;
  private _visibleAttrsMemo: { src?: ICustomAttributeConfig[]; hidden?: string[]; out: ICustomAttributeConfig[] } = { out: NO_ATTRIBUTES };
  // External people read from the CSV file (merged with the inline ones)
  private _csv: IExternalCsvResult = { people: [], missingColumns: [] };
  private _reportSeq = 0;

  constructor(props: ISmartOrgChartProps) {
    super(props);
    this._instanceId   = props.context?.instanceId || '';
    const loaded       = loadUserSettings(props.defaultFontScale || 1, this._instanceId);
    this._fontScaleOverridden = loaded.fontScaleOverridden;
    const mockSize     = readMockSize(this._instanceId);
    this.state = {
      currentView: readCurrentView(props.defaultView || 'directory', this._instanceId),
      isSettingsOpen: false,
      graphService: null,
      userSettings: loaded.settings,
      mockSize,
      serviceGen: 0,
      isRefreshing: false,
      dataIncomplete: false,
    };
  }

  public async componentDidMount(): Promise<void> {
    this._mounted = true;
    await this._initGraphService();
  }

  public componentWillUnmount(): void {
    this._mounted = false;
    this._initRequest++;
  }

  public async componentDidUpdate(prev: ISmartOrgChartProps): Promise<void> {
    // Admin changed Default Font Size — apply it unless this user picked their own
    if (prev.defaultFontScale !== this.props.defaultFontScale && !this._fontScaleOverridden) {
      const fontScale = this.props.defaultFontScale || 1;
      this.setState(s => ({ userSettings: { ...s.userSettings, fontScale } }));
    }

    const serviceChanged =
      prev.useDemoData         !== this.props.useDemoData ||
      prev.dataSource          !== this.props.dataSource  ||
      prev.dottedLineAttribute !== this.props.dottedLineAttribute;
    const filtersChanged =
      prev.excludedAccounts       !== this.props.excludedAccounts ||
      prev.hideDisabledAccounts   !== this.props.hideDisabledAccounts ||
      prev.hideGuestUsers         !== this.props.hideGuestUsers ||
      prev.restrictToTenantDomain !== this.props.restrictToTenantDomain ||
      prev.hideNoJobTitle         !== this.props.hideNoJobTitle ||
      prev.hideNoDepartment       !== this.props.hideNoDepartment ||
      prev.onlyLicensedUsers      !== this.props.onlyLicensedUsers;
    // Compared by content, not reference — which custom attributes are
    // configured changes what GraphService fetches ($select), so it needs a
    // fresh service; unlike the filters above, updateFilterOptions can't apply it.
    const customFieldsChanged = this._customFieldsKey(prev.customAttributes) !== this._customFieldsKey(this.props.customAttributes);
    const externalPeopleChanged = this._externalPeopleKey(prev.externalPeople) !== this._externalPeopleKey(this.props.externalPeople);
    const externalCsvChanged = (prev.externalPeopleCsvUrl || '').trim() !== (this.props.externalPeopleCsvUrl || '').trim();

    if (serviceChanged || customFieldsChanged) {
      await this._initGraphService();
    } else if ((filtersChanged || externalPeopleChanged || externalCsvChanged) && this.state.graphService) {
      // Re-derive from the already-downloaded data in memory — no tenant re-download.
      // Bumping serviceGen remounts the views so they read the new result.
      const service = this.state.graphService;
      if (filtersChanged) service.updateFilterOptions(this._buildFilterOptions(this._getTenantDomain()));
      if (externalCsvChanged) await this._loadExternalCsv();
      if (!this._mounted || service !== this.state.graphService) return;
      if (externalPeopleChanged || externalCsvChanged) this._applyExternalPeople(service);
      this.setState(s => ({ serviceGen: s.serviceGen + 1 }));
    }
  }

  // Only the fields that affect the tree — edits to a row that are still
  // incomplete (no name yet) change the key too, which is harmless.
  private _externalPeopleKey(people: IExternalPersonConfig[] | undefined): string {
    return JSON.stringify((people || []).map(p => [p.id, p.name, p.jobTitle, p.email || '', p.managerEmail]));
  }

  // Reads the configured CSV file (or the demo stand-in). Never throws; a
  // failure leaves the file's people empty and is reported to the property pane.
  private async _loadExternalCsv(): Promise<void> {
    const fileUrl = (this.props.externalPeopleCsvUrl || '').trim();
    if (!fileUrl) {
      this._csv = { people: [], missingColumns: [] };
    } else if (fileUrl === DEMO_EXTERNAL_CSV_URL || isLocalHost()) {
      // Demo stand-in. Anywhere else — including a real site with Use Demo Data on — the file is
      // read for real; its manager emails then need to match the (demo) people to be placed.
      const webUrl = this.props.context?.pageContext?.web?.absoluteUrl || '';
      this._csv = fileUrl === DEMO_EXTERNAL_CSV_URL
        ? parseExternalPeopleCsv(DEMO_EXTERNAL_CSV_TEXT)
        : { people: [], missingColumns: [], error: toServerRelativePath(fileUrl, webUrl) ? 'notFound' : 'invalidUrl', detail: 'local workbench: only the demo file is available' };
    } else {
      const { spHttpClient, pageContext } = this.props.context;
      this._csv = await loadExternalPeopleFromCsv(spHttpClient, pageContext.web.absoluteUrl, fileUrl);
    }
  }

  // Hands the service inline + CSV people, then tells the property pane how they resolved
  private _applyExternalPeople(service: GraphService): void {
    service.updateExternalPeople((this.props.externalPeople || []).concat(this._csv.people));
    this._reportExternalPeople(service);
  }

  private _reportExternalPeople(service: GraphService): void {
    const report = this.props.onExternalPeopleStatus;
    if (!report) return;
    const seq = ++this._reportSeq;
    const emit = (): void => {
      if (!this._mounted || seq !== this._reportSeq) return;
      report({
        csvError: this._csv.error,
        csvDetail: this._csv.detail,
        csvCount: this._csv.people.length,
        missingColumns: this._csv.missingColumns,
        unresolved: service.getExternalPeopleStatus().unresolved,
      });
    };
    // Resolution happens when the directory has loaded; the load is shared with the views
    service.getAllUsers().then(emit, emit);
  }

  private _isDemoMode(): boolean {
    return window.location.hostname === 'localhost' || !!this.props.useDemoData;
  }

  /**
   * Tenant domain for "Only show tenant users", derived from the current
   * user's email. Undefined when the restriction is off, and in demo mode —
   * demo users are @contoso.com, so restricting to the real tenant's domain
   * would hide everyone.
   */
  private _getTenantDomain(): string | undefined {
    if (this._isDemoMode() || !this.props.restrictToTenantDomain) return undefined;
    const userEmail = (this.props.context?.pageContext?.user?.email || '').toLowerCase();
    const atIdx = userEmail.lastIndexOf('@');
    return atIdx > 0 ? userEmail.substring(atIdx + 1) : undefined;
  }

  private _customFieldsKey(config: ICustomAttributeConfig[] | undefined): string {
    // Built-in card fields need no fetching, so toggling them must not rebuild the service
    return (config || []).map(c => c.graphField).filter(f => !isBuiltInCardField(f)).sort().join(',');
  }

  private _buildFilterOptions(tenantDomain?: string): IUserFilterOptions {
    return {
      tenantDomain,
      excludedPatterns: (this.props.excludedAccounts || '')
        .split(',')
        .map(s => s.trim().toLowerCase())
        .filter(s => s.length > 0),
      hideGuestUsers:       this.props.hideGuestUsers       || false,
      hideDisabledAccounts: this.props.hideDisabledAccounts || false,
      hideNoJobTitle:       this.props.hideNoJobTitle       || false,
      hideNoDepartment:     this.props.hideNoDepartment     || false,
      onlyLicensedUsers:    this.props.onlyLicensedUsers    || false,
    };
  }

  private async _initGraphService(): Promise<void> {
    const request = ++this._initRequest;
    // Read the CSV file while the Graph client is being acquired
    const csvLoaded = this._loadExternalCsv();
    if (this._isDemoMode()) {
      await csvLoaded;
      if (!this._mounted || request !== this._initRequest) return;
      const filterOptions = this._buildFilterOptions(this._getTenantDomain());
      this.setState(prev => ({
        graphService: this._withExternalPeople(new MockGraphService(prev.mockSize, filterOptions)),
        serviceGen: prev.serviceGen + 1,
      }));
      return;
    }
    const { spHttpClient, msGraphClientFactory, pageContext } = this.props.context;
    let graphClient: MSGraphClientV3 | undefined;
    try {
      graphClient = await msGraphClientFactory.getClient('3');
    } catch {
      // Graph client unavailable — fall back to SP Search only
    }
    await csvLoaded;
    // A newer init (or an unmount) happened while awaiting the client
    if (!this._mounted || request !== this._initRequest) return;

    const filterOptions = this._buildFilterOptions(this._getTenantDomain());

    const service = new GraphService(
      spHttpClient,
      pageContext.web.absoluteUrl,
      graphClient,
      this.props.dataSource || 'auto',
      filterOptions,
      this.props.dottedLineAttribute || '',
      (this.props.customAttributes || []).map(c => c.graphField),
      pageContext.user?.loginName || pageContext.user?.email || ''
    );
    this.setState(prev => ({ graphService: this._withExternalPeople(service), serviceGen: prev.serviceGen + 1 }));
  }

  private _withExternalPeople(service: GraphService): GraphService {
    this._applyExternalPeople(service);
    this._checkDataComplete(service);
    return service;
  }

  // Once the directory has loaded, tell the user if the download stopped early.
  // The load is shared with the views, so this adds no request.
  private _checkDataComplete(service: GraphService): void {
    service.getAllUsers().then(() => {
      if (this._mounted && this.state.graphService === service) {
        this.setState({ dataIncomplete: service.isDataIncomplete() });
      }
    }, () => { /* the views surface load errors themselves */ });
  }

  private _setMockSize = (size: MockCompanySize): void => {
    lsSet(LS_MOCK_KEY, this._instanceId, String(size));
    this._initRequest++;
    this.setState(prev => ({
      mockSize: size,
      graphService: this._withExternalPeople(new MockGraphService(size, this._buildFilterOptions())),
      serviceGen: prev.serviceGen + 1,
    }));
  }

  private _toggleView = (): void => {
    const newView: 'directory' | 'orgchart' = this.state.currentView === 'directory' ? 'orgchart' : 'directory';
    lsSet(LS_VIEW_KEY, this._instanceId, newView);
    this.setState({ currentView: newView });
  }

  private _refreshTitle(): string {
    const service = this.state.graphService;
    const when = formatLastLoaded(service ? service.getLastLoaded() : null, getEffectiveLocale(this.props.context));
    return formatString(strings.Header_RefreshTitle, { when });
  }

  // The last-loaded time changes when the views finish loading, which doesn't
  // re-render this component — so update the tooltip just before it shows.
  private _updateRefreshTitle = (e: React.SyntheticEvent<unknown>): void => {
    (e.currentTarget as unknown as HTMLElement).title = this._refreshTitle();
  }

  private _refreshData = async (): Promise<void> => {
    const service = this.state.graphService;
    if (!service || this.state.isRefreshing) return;
    this.setState({ isRefreshing: true });
    try {
      await service.refresh();
      await this._loadExternalCsv();
      this._applyExternalPeople(service);
    } catch {
      // ignore — the views surface any load error when they remount
    }
    if (!this._mounted) return;
    this.setState(s => ({ isRefreshing: false, serviceGen: s.serviceGen + 1 }));
    this._checkDataComplete(service);
  }

  private _openSettings = (): void => {
    this.setState({ isSettingsOpen: true });
  }

  private _closeSettings = (): void => {
    this.setState({ isSettingsOpen: false });
  }

  private _saveSettings = (settings: IUserSettings): void => {
    this._persistSettings(settings);
    this.setState({ userSettings: settings, isSettingsOpen: false });
  }

  private _setAlphabetField = (alphabetFilterField: IUserSettings['alphabetFilterField']): void => {
    const settings = { ...this.state.userSettings, alphabetFilterField };
    this._persistSettings(settings);
    this.setState({ userSettings: settings });
  }

  // The reader's own Directory list columns; undefined puts everything back to the defaults
  private _setListColumns = (listColumns: IUserSettings['listColumns']): void => {
    const settings = { ...this.state.userSettings };
    if (listColumns) settings.listColumns = listColumns; else delete settings.listColumns;
    this._persistSettings(settings);
    this.setState({ userSettings: settings });
  }

  // The admin's fields minus any this reader switched off; the same array is returned while
  // neither input changed, so the views don't see a new list on every render.
  private _visibleAttributes(hidden: string[] | undefined): ICustomAttributeConfig[] {
    const src = this.props.customAttributes || NO_ATTRIBUTES;
    const memo = this._visibleAttrsMemo;
    if (memo.src === src && memo.hidden === hidden) return memo.out;
    const out = hidden && hidden.length ? src.filter(c => hidden.indexOf(c.id) < 0) : src;
    this._visibleAttrsMemo = { src, hidden, out };
    return out;
  }

  // Standard fields (email, phone, ...) the admin put in the field list; taken from the
  // unfiltered list so a reader hiding one doesn't bring the fixed version back
  private _adoptedMemo: { src?: ICustomAttributeConfig[]; out: IAdoptedStandardFields } = { out: getAdoptedStandardFields(undefined) };
  private _adoptedFields(): IAdoptedStandardFields {
    const src = this.props.customAttributes || NO_ATTRIBUTES;
    if (this._adoptedMemo.src !== src) this._adoptedMemo = { src, out: getAdoptedStandardFields(src) };
    return this._adoptedMemo.out;
  }

  // Graph fields in the unfiltered admin list (same reasoning as _adoptedFields)
  private _listedMemo: { src?: ICustomAttributeConfig[]; out: string[] } = { out: [] };
  private _listedFields(): string[] {
    const src = this.props.customAttributes || NO_ATTRIBUTES;
    if (this._listedMemo.src !== src) this._listedMemo = { src, out: getListedGraphFields(src) };
    return this._listedMemo.out;
  }

  private _persistSettings = (settings: IUserSettings): void => {
    // Only persist the font size when the user chose something other than the
    // admin default, so later changes to that default still reach them
    const overridden = (settings.fontScale || 1) !== (this.props.defaultFontScale || 1);
    this._fontScaleOverridden = overridden;
    const toStore: { [key: string]: unknown } = { ...settings, [FONT_OVERRIDE_FLAG]: overridden };
    if (!overridden) delete toStore.fontScale;
    lsSet(LS_KEY, this._instanceId, JSON.stringify(toStore));
  }

  public render(): React.ReactElement<ISmartOrgChartProps> {
    const { currentView, isSettingsOpen, graphService, userSettings, mockSize, serviceGen, isRefreshing } = this.state;
    const { accentColor, defaultLayout, logoUrl, companyName, directoryLabel, orgChartLabel } = this.props;
    // On an inverted host (a dark SharePoint section, or Teams dark/contrast) the
    // default Modern theme would be a bright panel on a dark page, so it follows the
    // host. A theme the admin picked on purpose is always respected.
    const theme = this.props.theme === 'modern' && this.props.hostIsInverted ? 'dark' : this.props.theme;
    const meta        = getViewMeta(directoryLabel, orgChartLabel)[currentView];
    const resolvedLogoUrl = (() => {
      if (!logoUrl) return '';
      if (logoUrl.startsWith('http://') || logoUrl.startsWith('https://')) return logoUrl;
      // Relative paths can't be served from the local dev server
      if (window.location.hostname === 'localhost') return '';
      if (logoUrl.startsWith('/')) return `${window.location.origin}${logoUrl}`;
      // Site-relative (no leading slash) — resolve against the SharePoint site URL
      const siteUrl = (this.props.context?.pageContext?.web?.absoluteUrl || '').replace(/\/$/, '');
      return siteUrl ? `${siteUrl}/${logoUrl}` : '';
    })();

    const isCustomTheme = theme === 'custom';
    const containerStyle = {
      '--soc-font-scale': userSettings.fontScale || 1,
      ...(isCustomTheme ? getAccentCssVars(accentColor) : {}),
    } as React.CSSProperties;

    return (
      <div className={styles.container} style={containerStyle}>
        <div className={`${styles.header} ${isCustomTheme ? styles.headerCustom : ''}`}>
          <div className={styles.brandArea}>
            {resolvedLogoUrl && (
              <img
                key={resolvedLogoUrl}
                src={resolvedLogoUrl}
                // Decorative when the company name is shown right beside it
                alt={companyName ? '' : strings.Header_CompanyLogoAlt}
                className={styles.logo}
                onError={e => { (e.currentTarget as HTMLImageElement).style.display = 'none'; }}
              />
            )}
            <div className={styles.viewTitle}>
              {companyName && (
                <>
                  <span className={styles.companyName}>{companyName}</span>
                  <span className={styles.brandDivider}>·</span>
                </>
              )}
              <Icon iconName={meta.icon} className={styles.viewIcon} />
              <span>{meta.label}</span>
            </div>
          </div>

          <div className={styles.headerActions}>
            <IconButton
              iconProps={{ iconName: 'Refresh' }}
              title={this._refreshTitle()}
              ariaLabel={isRefreshing ? strings.Header_RefreshingAria : strings.Header_RefreshAria}
              onClick={this._refreshData}
              onMouseEnter={this._updateRefreshTitle}
              onFocus={this._updateRefreshTitle}
              disabled={!graphService || isRefreshing}
              className={styles.actionBtn}
            />
            <IconButton
              iconProps={{ iconName: meta.toggleIcon }}
              title={meta.toggleTitle}
              ariaLabel={meta.toggleTitle}
              onClick={this._toggleView}
              className={styles.actionBtn}
            />
            <IconButton
              iconProps={{ iconName: 'Settings' }}
              title={strings.Header_PreferencesTitle}
              ariaLabel={strings.Header_PreferencesAria}
              onClick={this._openSettings}
              className={styles.actionBtn}
            />
          </div>
        </div>

        {this.state.dataIncomplete && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline role="status">
            {strings.Notice_DataIncomplete}
          </MessageBar>
        )}

        <ExternalBadgeContext.Provider value={this.props.showExternalBadge !== false}>
        <div className={styles.content}>
          {currentView === 'directory' && graphService && (
            <EmployeeDirectory
              key={`dir-${serviceGen}`}
              graphService={graphService}
              instanceId={this._instanceId}
              alphabetFilterField={userSettings.alphabetFilterField}
              onAlphabetFieldChange={this._setAlphabetField}
              cardSize={userSettings.cardSize}
              showEmail={userSettings.showEmail}
              showPhone={userSettings.showPhone}
              showDepartment={userSettings.showDepartment}
              showOffice={userSettings.showOffice}
              pageSize={this.props.pageSize}
              allowCsvExport={this.props.allowCsvDownload !== false}
              showDeptFilter={this.props.enableDirectoryDeptFilter !== false}
              showOfficeFilter={this.props.enableDirectoryOfficeFilter !== false}
              theme={theme}
              accentColor={accentColor}
              customAttributes={this._visibleAttributes(userSettings.hiddenFields)}
              adoptedFields={this._adoptedFields()}
              listColumns={userSettings.listColumns}
              onListColumnsChange={this._setListColumns}
            />
          )}

          {currentView === 'orgchart' && graphService && (
            <OrgChart
              key={`org-${serviceGen}`}
              graphService={graphService}
              instanceId={this._instanceId}
              locale={getEffectiveLocale(this.props.context)}
              topLevelUser={this.props.topLevelUser}
              onTopLevelUserChosen={this.props.onTopLevelUserChosen}
              levelsBelow={this.props.levelsBelow}
              levelsAbove={userSettings.levelsAbove}
              showDepartment={userSettings.showDepartment}
              showOffice={userSettings.showOffice}
              theme={theme}
              accentColor={accentColor}
              customAttributes={this._visibleAttributes(userSettings.hiddenFields)}
              listedFields={this._listedFields()}
              profileFieldOrder={this.props.profileFieldOrder}
              currentUserEmail={this.props.context?.pageContext?.user?.email || ''}
              compactCards={userSettings.compactCards}
              defaultLayout={defaultLayout || 'vertical'}
              enableFindMe={this.props.enableFindMe !== false}
              enableLayoutToggle={this.props.enableLayoutToggle !== false}
              enableStats={this.props.enableStats !== false}
              enableDeptFilter={this.props.enableDeptFilter !== false}
              enableUserFilter={this.props.enableUserFilter !== false}
              defaultZoom={this.props.defaultZoom ?? 0}
              allowPdfExport={!this.props.isTeams && this.props.allowPdfDownload !== false}
              allowCsvExport={this.props.allowCsvDownload !== false}
              allowImageExport={this.props.allowImageDownload !== false}
            />
          )}
        </div>
        </ExternalBadgeContext.Provider>

        <SettingsPanel
          isOpen={isSettingsOpen}
          settings={userSettings}
          customAttributes={this.props.customAttributes || NO_ATTRIBUTES}
          defaultSettings={buildDefaultSettings(this.props.defaultFontScale)}
          locale={getEffectiveLocale(this.props.context)}
          onDismiss={this._closeSettings}
          onSave={this._saveSettings}
          mockSize={this._isDemoMode() ? mockSize : undefined}
          onMockSizeChange={this._isDemoMode() ? this._setMockSize : undefined}
        />
      </div>
    );
  }
}
