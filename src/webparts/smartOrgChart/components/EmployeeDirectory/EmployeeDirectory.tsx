import * as React from 'react';
import { Spinner, SpinnerSize } from '@fluentui/react/lib/Spinner';
import { Icon } from '@fluentui/react/lib/Icon';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Dropdown, IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { IconButton } from '@fluentui/react/lib/Button';
import { IContextualMenuProps } from '@fluentui/react/lib/ContextualMenu';
import { Callout, DirectionalHint } from '@fluentui/react/lib/Callout';
import { downloadVCard, profileUrl, teamsCallUrl, teamsMeetingUrl } from '../contactActions';
import { IGraphUser, PresenceAvailability, ICustomAttributeConfig } from '../../../../services/GraphService';
import { IEmployeeDirectoryProps } from './IEmployeeDirectoryProps';
import { exportDirectoryToExcel } from '../../../../services/PdfExportService';
import { EXTERNAL_BADGE, ExternalBadgeContext, PRESENCE_COLOR, PRESENCE_LABEL, getInitials } from '../personUtils';
import { ICardFieldContext, applyFieldOrder, enabledCardFields, getCardFieldHref, getCardFieldIcon, getCardFieldValue } from '../cardFields';
import { getAccentCssVars } from '../colorUtils';
import { formatString } from '../localeUtils';
import * as strings from 'SmartOrgChartWebPartStrings';
import styles from './EmployeeDirectory.module.scss';

// '#' collects names that don't start with A–Z (digits, symbols, other scripts)
const OTHER_BUCKET = '#';
const ALPHABET = ['All', ...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split(''), OTHER_BUCKET];

const SEARCH_DEBOUNCE_MS = 200;

// Natural ordering for sortable columns, so "Floor 2" sorts before "Floor 10"
const SORT_COLLATOR = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

// Letters that don't decompose under NFD but read as a Latin base letter
const SPECIAL_LETTERS: { [ch: string]: string } = {
  'Ø': 'O', 'Œ': 'O', 'Æ': 'A', 'Ð': 'D', 'Đ': 'D', 'Ł': 'L', 'Þ': 'T', 'ß': 'S', 'ẞ': 'S',
};

/** Alphabet bucket for a name: its first letter without diacritics, or '#'. */
function letterBucket(name: string): string {
  const first = (name || '').trim().charAt(0);
  if (!first) return OTHER_BUCKET;
  let ch = first.normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().charAt(0);
  if (SPECIAL_LETTERS[ch]) ch = SPECIAL_LETTERS[ch];
  return ch >= 'A' && ch <= 'Z' ? ch : OTHER_BUCKET;
}

type ViewMode = 'card' | 'list';

const LS_VIEWMODE_KEY = 'smartOrgChart_dirViewMode';

function viewModeKey(instanceId: string): string {
  return instanceId ? `${LS_VIEWMODE_KEY}_${instanceId}` : LS_VIEWMODE_KEY;
}

function readViewMode(instanceId: string): ViewMode {
  try {
    const v = localStorage.getItem(viewModeKey(instanceId));
    if (v === 'card' || v === 'list') return v;
  } catch { /* ignore */ }
  return 'card';
}

/** Per-user values derived once when users load, so filtering stays cheap. */
interface IUserIndex {
  searchKey: string;
  firstLetter: string;
  lastLetter: string;
  lastNameKey: string;
}

/** URL parameter names for the shareable Directory state (one Directory per page is assumed). */
const URL_SEARCH = 'socq';
const URL_LETTER = 'socl';
const URL_DEPT = 'socd';
const URL_OFFICE = 'soco';
const URL_PAGE = 'socp';
const URL_FIELD_PREFIX = 'socf_';

function readUrlState(): Partial<IEmployeeDirectoryState> {
  const out: Partial<IEmployeeDirectoryState> = {};
  try {
    const p = new URLSearchParams(window.location.search);
    const q = p.get(URL_SEARCH);
    if (q) { out.searchInput = q; out.searchQuery = q; }
    const l = p.get(URL_LETTER);
    if (l && !q && (l === OTHER_BUCKET || /^[A-Z]$/.test(l))) out.selectedLetter = l;
    const d = p.getAll(URL_DEPT);
    if (d.length) out.selectedDepartments = d;
    const o = p.get(URL_OFFICE);
    if (o) out.selectedOffice = o;
    const pg = parseInt(p.get(URL_PAGE) || '', 10);
    if (pg > 1) out.currentPage = pg;
    const ff: { [id: string]: string[] } = {};
    p.forEach((_, key) => {
      if (key.indexOf(URL_FIELD_PREFIX) === 0 && !ff[key.slice(URL_FIELD_PREFIX.length)]) {
        ff[key.slice(URL_FIELD_PREFIX.length)] = p.getAll(key);
      }
    });
    if (Object.keys(ff).length) out.fieldFilters = ff;
  } catch { /* ignore a malformed URL */ }
  return out;
}

function writeUrlState(s: IEmployeeDirectoryState): void {
  try {
    const p = new URLSearchParams(window.location.search);
    const drop: string[] = [];
    p.forEach((_, key) => { if (key.indexOf(URL_FIELD_PREFIX) === 0) drop.push(key); });
    [URL_SEARCH, URL_LETTER, URL_DEPT, URL_OFFICE, URL_PAGE, ...drop].forEach(k => p.delete(k));
    if (s.searchQuery.trim()) p.set(URL_SEARCH, s.searchQuery.trim());
    else if (s.selectedLetter !== 'All') p.set(URL_LETTER, s.selectedLetter);
    s.selectedDepartments.forEach(d => p.append(URL_DEPT, d));
    if (s.selectedOffice) p.set(URL_OFFICE, s.selectedOffice);
    if (s.currentPage > 1) p.set(URL_PAGE, String(s.currentPage));
    Object.keys(s.fieldFilters).forEach(id => s.fieldFilters[id].forEach(v => p.append(URL_FIELD_PREFIX + id, v)));
    const qs = p.toString();
    const next = window.location.pathname + (qs ? '?' + qs : '') + window.location.hash;
    if (next !== window.location.pathname + window.location.search + window.location.hash) {
      window.history.replaceState(window.history.state, '', next);
    }
  } catch { /* ignore */ }
}

interface IFilterCache {
  users: IGraphUser[];
  query: string;
  letter: string;
  /** departments + office + field filters, serialized */
  filters: string;
  field: 'firstName' | 'lastName';
  /** view mode + sort column + direction — sorting only applies to the list view */
  sort: string;
  result: IGraphUser[];
}

interface IEmployeeDirectoryState {
  users: IGraphUser[];
  isLoading: boolean;
  error: string | null;
  selectedLetter: string;
  /** What the search box shows — updates on every keystroke */
  searchInput: string;
  /** Debounced copy of searchInput that the filter actually uses */
  searchQuery: string;
  photos: { [id: string]: string | null };
  presenceMap: Map<string, PresenceAvailability>;
  currentPage: number;
  viewMode: ViewMode;
  selectedDepartments: string[];
  selectedOffice: string;
  /** Selected values per filterable field id */
  fieldFilters: { [attrId: string]: string[] };
  /** List view column the rows are sorted by ('' = the default order) */
  sortKey: string;
  sortDir: 'asc' | 'desc';
  /** Whether the list "Columns" chooser is open */
  columnsOpen: boolean;
}

/**
 * A list view column the reader can show, hide or move. Ids are the same as the sort keys:
 * jobTitle, department, office, email, phone, or attr:<configured field id>. The name column
 * (always first) and the chat button (always last) are not part of this.
 */
interface IListColumn {
  id: string;
  label: string;
  title?: string;
}

export class EmployeeDirectory extends React.Component<IEmployeeDirectoryProps, IEmployeeDirectoryState> {
  // Read as this.context — whether to draw the "External" badge
  public static contextType = ExternalBadgeContext;
  private _photoQueue: string[] = [];
  private _photoQueueSet: Set<string> = new Set();
  private _processingPhotos = false;
  private _mounted = false;
  private _presenceInterval: number | null = null;
  private _presenceDebounce: number | null = null;
  private _searchDebounce: number | null = null;
  private _containerRef = React.createRef<HTMLDivElement>();
  private _gridRef = React.createRef<HTMLDivElement>();
  private _columnsBtnRef = React.createRef<HTMLButtonElement>();

  // Memoization — rebuilt only when their inputs change
  private _index: Map<string, IUserIndex> = new Map();
  private _indexUsers: IGraphUser[] | null = null;
  private _indexAttrs: ICustomAttributeConfig[] | null = null;
  private _filterCache: IFilterCache | null = null;
  private _optionsUsers: IGraphUser[] | null = null;
  private _optionsAttrs: ICustomAttributeConfig[] | null = null;
  private _fieldOptions: { [attrId: string]: IDropdownOption[] } = {};
  private _filterAttrsSource: ICustomAttributeConfig[] | null = null;
  private _filterAttrs: ICustomAttributeConfig[] = [];
  private _deptOptions: IDropdownOption[] = [];
  private _officeOptions: IDropdownOption[] = [];
  // Admin-configured attributes visible in the Directory — recomputed only
  // when props.customAttributes changes, not on every render/keystroke.
  private _dirAttrsSource: ICustomAttributeConfig[] | null = null;
  private _dirAttrs: ICustomAttributeConfig[] = [];

  constructor(props: IEmployeeDirectoryProps) {
    super(props);
    this.state = {
      users: [], isLoading: true, error: null,
      selectedLetter: 'All', searchInput: '', searchQuery: '',
      photos: {}, presenceMap: new Map(), currentPage: 1,
      viewMode: readViewMode(props.instanceId),
      selectedDepartments: [], selectedOffice: '',
      fieldFilters: {},
      sortKey: '', sortDir: 'asc', columnsOpen: false,
      ...readUrlState()
    };
  }

  public async componentDidMount(): Promise<void> {
    this._mounted = true;
    await this._loadUsers();
    if (!this._mounted) return;
    this._refreshPresence().catch(() => { /* ignore */ });
    this._presenceInterval = window.setInterval(() => {
      this._refreshPresence().catch(() => { /* ignore */ });
    }, 60_000);
    document.addEventListener('visibilitychange', this._onVisibilityChange);
  }

  // Polling pauses while the tab is hidden (see _refreshPresence), so catch up
  // right away when the user comes back instead of waiting for the next tick
  private _onVisibilityChange = (): void => {
    if (!document.hidden) this._refreshPresence().catch(() => { /* ignore */ });
  }

  public componentDidUpdate(prevProps: IEmployeeDirectoryProps, prevState: IEmployeeDirectoryState): void {
    if (
      prevState.searchQuery !== this.state.searchQuery ||
      prevState.selectedLetter !== this.state.selectedLetter ||
      prevState.currentPage !== this.state.currentPage ||
      prevState.selectedDepartments !== this.state.selectedDepartments ||
      prevState.selectedOffice !== this.state.selectedOffice ||
      prevState.fieldFilters !== this.state.fieldFilters
    ) {
      writeUrlState(this.state);
    }
    if (prevProps.alphabetFilterField !== this.props.alphabetFilterField) {
      this.setState({ selectedLetter: 'All', currentPage: 1 });
      return;
    }
    if (
      prevState.users !== this.state.users ||
      prevState.selectedLetter !== this.state.selectedLetter ||
      prevState.searchQuery !== this.state.searchQuery ||
      prevState.currentPage !== this.state.currentPage ||
      prevState.selectedDepartments !== this.state.selectedDepartments ||
      prevState.selectedOffice !== this.state.selectedOffice ||
      prevState.fieldFilters !== this.state.fieldFilters ||
      prevProps.pageSize !== this.props.pageSize
    ) {
      const paged = this._getCurrentPageUsers();
      this._enqueuePhotos(paged.map(u => u.id));
      // Presence for the newly visible page — debounced so rapid filter
      // changes don't fire a Graph call for every transient page
      if (this._presenceDebounce !== null) window.clearTimeout(this._presenceDebounce);
      this._presenceDebounce = window.setTimeout(() => {
        this._presenceDebounce = null;
        this._refreshPresence().catch(() => { /* ignore */ });
      }, 500);
    }
  }

  public componentWillUnmount(): void {
    this._mounted = false;
    document.removeEventListener('visibilitychange', this._onVisibilityChange);
    if (this._presenceInterval !== null) {
      window.clearInterval(this._presenceInterval);
      this._presenceInterval = null;
    }
    if (this._presenceDebounce !== null) {
      window.clearTimeout(this._presenceDebounce);
      this._presenceDebounce = null;
    }
    if (this._searchDebounce !== null) {
      window.clearTimeout(this._searchDebounce);
      this._searchDebounce = null;
    }
  }

  private async _refreshPresence(): Promise<void> {
    // Nobody is looking at a hidden tab — don't spend Graph calls on it
    if (!this._mounted || document.hidden) return;
    // Only request presence for the page of users currently on screen
    const paged = this._getCurrentPageUsers();
    if (paged.length === 0) return;
    const result = await this.props.graphService.getPresence(paged.map(u => u.id));
    if (!this._mounted) return;
    // Most polls change nothing; skip the state update (and the re-render of
    // every visible card) unless something actually did
    const prev = this.state.presenceMap;
    let changed = prev.size !== result.size;
    if (!changed) result.forEach((v, k) => { if (prev.get(k) !== v) changed = true; });
    // Copy so a map the service keeps mutating can't change state behind React's back
    if (changed) this.setState({ presenceMap: new Map(result) });
  }

  private _getCurrentPageUsers(): IGraphUser[] {
    const filtered = this._getFilteredUsers();
    const { pageSize } = this.props;
    const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
    const safePage = Math.min(this.state.currentPage, totalPages);
    return filtered.slice((safePage - 1) * pageSize, safePage * pageSize);
  }

  /** The fixed-slot show flags, minus any standard field the admin moved into the field list. */
  private _fixedFieldFlags(): { showEmail: boolean; showPhone: boolean; showDepartment: boolean; showOffice: boolean } {
    const { adoptedFields: a } = this.props;
    return {
      showEmail: this.props.showEmail && !(a && a.email),
      showPhone: this.props.showPhone && !(a && a.phone),
      showDepartment: this.props.showDepartment && !(a && a.department),
      showOffice: this.props.showOffice && !(a && a.office),
    };
  }

  public exportExcel(): void {
    const { showEmail, showPhone, showDepartment, showOffice } = this._fixedFieldFlags();
    // The configured fields go in too, in the order they're shown
    const extraColumns = this._getDirectoryAttributes().map(attr => ({
      label: attr.label,
      get: (u: IGraphUser) => this._getFieldValue(u, attr),
    }));
    exportDirectoryToExcel(this._getFilteredUsers(), { showEmail, showPhone, showDepartment, showOffice, extraColumns });
  }

  private async _loadUsers(): Promise<void> {
    try {
      // GraphService/MockGraphService both return the list pre-sorted by display name
      const users = await this.props.graphService.getAllUsers();
      if (!this._mounted) return;
      this._buildIndex(users);
      this.setState({ users, isLoading: false });
    } catch (err) {
      const detail = err instanceof Error && err.message
        ? err.message
        : strings.Directory_LoadFailedFallback;
      if (this._mounted) this.setState({ isLoading: false, error: formatString(strings.Directory_LoadFailedPrefix, { detail }) });
    }
  }

  private _buildIndex(users: IGraphUser[]): void {
    // The search text includes the configured card fields, so a change to
    // which fields are shown must rebuild the index too (the array reference
    // only changes when props.customAttributes does)
    const attrs = this._getDirectoryAttributes();
    if (this._indexUsers === users && this._indexAttrs === attrs) return;
    // Searchable: anything a person would reasonably type for something they can
    // see on a card. The direct-report count is left out — a number like "5"
    // would match half the directory.
    const searchAttrs = attrs.filter(a => a.graphField !== 'directReports');
    const index = new Map<string, IUserIndex>();
    users.forEach(u => {
      const fieldValues = searchAttrs.map(a => this._getFieldValue(u, a));
      index.set(u.id, {
        searchKey: [u.displayName, u.mail, u.jobTitle, u.department, u.officeLocation,
                    u.userPrincipalName, u.mobilePhone, ...(u.businessPhones || []), ...fieldValues]
          .map(v => (v || '').toLowerCase())
          .join('\n'),
        firstLetter: letterBucket(this._getFirstName(u.displayName)),
        lastLetter: letterBucket(this._getLastName(u.displayName)),
        lastNameKey: (this._getLastName(u.displayName) + ' ' + (u.displayName || '')).toLowerCase(),
      });
    });
    this._index = index;
    this._indexUsers = users;
    this._indexAttrs = attrs;
    this._filterCache = null;   // cached results were computed against the old index
  }

  private _enqueuePhotos(ids: string[]): void {
    const toLoad = ids.filter(id => !(id in this.state.photos) && !this._photoQueueSet.has(id));
    toLoad.forEach(id => { this._photoQueue.push(id); this._photoQueueSet.add(id); });
    if (!this._processingPhotos) this._drainPhotoQueue().catch(() => { /* ignore */ });
  }

  private async _drainPhotoQueue(): Promise<void> {
    this._processingPhotos = true;
    // Batch setState calls — one render per 10 photos instead of one per photo
    let batch: { [id: string]: string | null } = {};
    const flush = (): void => {
      const toApply = batch;
      batch = {};
      if (this._mounted && Object.keys(toApply).length > 0) {
        this.setState(prev => ({ photos: { ...prev.photos, ...toApply } }));
      }
    };
    try {
      while (this._photoQueue.length > 0 && this._mounted) {
        const id = this._photoQueue.shift();
        if (!id) break;
        this._photoQueueSet.delete(id);
        if (id in this.state.photos || id in batch) continue;
        try {
          batch[id] = await this.props.graphService.getUserPhoto(id);
        } catch {
          batch[id] = null;   // show initials rather than stalling the queue
        }
        if (Object.keys(batch).length >= 10) flush();
      }
      flush();
    } finally {
      this._processingPhotos = false;
    }
  }

  /** A photo URL that fails to load falls back to initials. */
  private _onPhotoError = (userId: string): void => {
    if (!this._mounted) return;
    this.setState(prev => ({ photos: { ...prev.photos, [userId]: null } }));
  }

  private _getFirstName(dn: string): string { return (dn || '').split(' ')[0] || ''; }
  private _getLastName(dn: string): string {
    const p = (dn || '').split(' ').filter(x => x);
    return p.length > 1 ? p[p.length - 1] : p[0] || '';
  }
  private _getPhone(user: IGraphUser): string {
    return user.mobilePhone || (user.businessPhones && user.businessPhones[0]) || '';
  }

  /** Value of a configured field: a built-in (manager, phones, ...) or a custom Entra ID attribute. */
  private _getFieldValue(user: IGraphUser, attr: ICustomAttributeConfig): string {
    // Only the two org-data built-ins need the service; look them up just for those
    const ctx: ICardFieldContext = {};
    if (attr.graphField === 'manager') ctx.managerName = this.props.graphService.getManager(user.id)?.displayName;
    else if (attr.graphField === 'directReports') ctx.directReportCount = this.props.graphService.getDirectReportCount(user.id);
    return getCardFieldValue(user, attr.graphField, ctx);
  }

  private _fieldIcon(attr: ICustomAttributeConfig): string {
    return getCardFieldIcon(attr.graphField);
  }

  private _fieldHref(attr: ICustomAttributeConfig, value: string): string | undefined {
    return getCardFieldHref(attr.graphField, value);
  }

  /** Directory-visible configured fields, in the admin's order — memoized on the props array reference. */
  private _getDirectoryAttributes(): ICustomAttributeConfig[] {
    const { customAttributes } = this.props;
    if (this._dirAttrsSource !== customAttributes) {
      this._dirAttrs = enabledCardFields(customAttributes, 'directory');
      this._dirAttrsSource = customAttributes;
    }
    return this._dirAttrs;
  }

  /** Fields the admin marked "Filter by this field" (department/office already have filters). */
  private _getFilterableAttributes(): ICustomAttributeConfig[] {
    const { customAttributes } = this.props;
    if (this._filterAttrsSource !== customAttributes) {
      this._filterAttrs = (customAttributes || []).filter(a =>
        a.filterable && a.graphField && a.graphField !== 'department' && a.graphField !== 'officeLocation'
        && a.graphField !== 'directReports');
      this._filterAttrsSource = customAttributes;
    }
    return this._filterAttrs;
  }

  /** Department and office dropdown options — rebuilt only when the user list changes. */
  private _ensureOptions(): void {
    const { users } = this.state;
    const filterAttrs = this._getFilterableAttributes();
    if (this._optionsUsers === users && this._optionsAttrs === filterAttrs) return;
    this._optionsAttrs = filterAttrs;
    this._fieldOptions = {};
    filterAttrs.forEach(attr => {
      const seen: { [k: string]: boolean } = {};
      const vals: string[] = [];
      users.forEach(u => { const v = this._getFieldValue(u, attr); if (v && !seen[v]) { seen[v] = true; vals.push(v); } });
      this._fieldOptions[attr.id] = vals.sort(SORT_COLLATOR.compare).map(v => ({ key: v, text: v }));
    });
    const collect = (get: (u: IGraphUser) => string | undefined): string[] => {
      const seen: { [k: string]: boolean } = {};
      const out: string[] = [];
      users.forEach(u => { const v = get(u); if (v && !seen[v]) { seen[v] = true; out.push(v); } });
      return out.sort();
    };
    this._deptOptions = collect(u => u.department).map(d => ({ key: d, text: d }));
    this._officeOptions = [{ key: '', text: strings.Directory_AllOffices }, ...collect(u => u.officeLocation).map(o => ({ key: o, text: o }))];
    this._optionsUsers = users;
  }

  private _getFilteredUsers(): IGraphUser[] {
    const { users, selectedLetter, searchQuery, selectedDepartments, selectedOffice, fieldFilters,
            viewMode, sortKey, sortDir } = this.state;
    const filterAttrs = this._getFilterableAttributes();
    const filtersKey = JSON.stringify([selectedDepartments, selectedOffice, fieldFilters,
      filterAttrs.map(a => a.id)]);
    const { alphabetFilterField } = this.props;
    const query = searchQuery.trim().toLowerCase();
    // Column sorting belongs to the list view; cards keep the alphabetical order
    const sort = viewMode === 'list' && sortKey ? `${sortKey}|${sortDir}` : '';

    const c = this._filterCache;
    if (c && this._indexAttrs === this._getDirectoryAttributes() && c.users === users && c.query === query && c.letter === selectedLetter &&
        c.filters === filtersKey && c.field === alphabetFilterField && c.sort === sort) {
      return c.result;
    }

    this._buildIndex(users);
    const index = this._index;
    let result = users;

    if (query) {
      result = result.filter(u => {
        const entry = index.get(u.id);
        return !!entry && entry.searchKey.indexOf(query) >= 0;
      });
    } else if (selectedLetter !== 'All') {
      result = result.filter(u => {
        const entry = index.get(u.id);
        if (!entry) return false;
        return (alphabetFilterField === 'firstName' ? entry.firstLetter : entry.lastLetter) === selectedLetter;
      });
    }

    if (selectedDepartments.length) result = result.filter(u => selectedDepartments.indexOf(u.department || '') >= 0);
    if (selectedOffice) result = result.filter(u => u.officeLocation === selectedOffice);
    filterAttrs.forEach(attr => {
      const wanted = fieldFilters[attr.id];
      if (wanted && wanted.length) result = result.filter(u => wanted.indexOf(this._getFieldValue(u, attr)) >= 0);
    });

    // The list is ordered by first name as loaded; in Last Name mode reorder it so the
    // switch has a visible effect even with "All" selected
    if (alphabetFilterField === 'lastName') {
      const key = (u: IGraphUser): string => { const e = index.get(u.id); return e ? e.lastNameKey : ''; };
      result = result.slice().sort((a, b) => key(a).localeCompare(key(b)));
    }

    if (sort) {
      // Compute each value once, then sort — empty values always go last,
      // whichever direction is chosen
      const dir = sortDir === 'desc' ? -1 : 1;
      const values = new Map<string, string>();
      result.forEach(u => values.set(u.id, this._sortValue(u, sortKey)));
      result = result.slice().sort((a, b) => {
        const va = values.get(a.id) || '';
        const vb = values.get(b.id) || '';
        if (!va !== !vb) return va ? -1 : 1;
        return dir * SORT_COLLATOR.compare(va, vb);
      });
    }

    this._filterCache = {
      users, query, letter: selectedLetter, filters: filtersKey,
      field: alphabetFilterField, sort, result,
    };
    return result;
  }

  /** The text a list column sorts by. Column keys: name, jobTitle, department, office, email, phone, or attr:<id>. */
  private _sortValue(user: IGraphUser, key: string): string {
    switch (key) {
      case 'name':       return user.displayName || '';
      case 'jobTitle':   return user.jobTitle || '';
      case 'department': return user.department || '';
      case 'office':     return user.officeLocation || '';
      case 'email':      return user.mail || '';
      case 'phone':      return this._getPhone(user);
      default: {
        const attr = this._getDirectoryAttributes().filter(a => 'attr:' + a.id === key)[0];
        return attr ? this._getFieldValue(user, attr) : '';
      }
    }
  }

  /** Header click: ascending, then descending, then back to the default order. */
  private _toggleSort = (key: string): void => {
    this.setState(prev => {
      if (prev.sortKey !== key) return { sortKey: key, sortDir: 'asc' as const, currentPage: 1 };
      if (prev.sortDir === 'asc') return { sortKey: key, sortDir: 'desc' as const, currentPage: 1 };
      return { sortKey: '', sortDir: 'asc' as const, currentPage: 1 };
    });
  }

  /**
   * Every list column the reader could show, in the reader's order: the fixed-slot fields (minus any
   * the admin moved into the field list), then the configured fields. A saved order from an older
   * configuration is applied loosely — ids that no longer exist are ignored and new ones follow.
   */
  private _getListColumns(): IListColumn[] {
    const { showDepartment, showOffice, showEmail, showPhone } = this._fixedFieldFlags();
    const columns: IListColumn[] = [{ id: 'jobTitle', label: strings.Directory_ColumnJobTitle }];
    if (showDepartment) columns.push({ id: 'department', label: strings.Directory_ColumnDepartment });
    if (showOffice) columns.push({ id: 'office', label: strings.Directory_ColumnOffice });
    this._getDirectoryAttributes().forEach(attr => columns.push({ id: 'attr:' + attr.id, label: attr.label, title: attr.label }));
    if (showEmail) columns.push({ id: 'email', label: strings.Directory_ColumnEmail });
    if (showPhone) columns.push({ id: 'phone', label: strings.Directory_ColumnPhone });
    const pref = this.props.listColumns;
    return applyFieldOrder(columns, pref && pref.order);
  }

  private _getVisibleListColumns(): IListColumn[] {
    const pref = this.props.listColumns;
    const hidden = pref ? pref.hidden : [];
    return this._getListColumns().filter(c => hidden.indexOf(c.id) < 0);
  }

  private _saveListColumns(order: string[], hidden: string[]): void {
    if (this.props.onListColumnsChange) this.props.onListColumnsChange({ order, hidden });
  }

  private _toggleListColumn = (id: string, show: boolean): void => {
    const pref = this.props.listColumns;
    const hidden = (pref ? pref.hidden : []).filter(h => h !== id);
    if (!show) hidden.push(id);
    this._saveListColumns(this._getListColumns().map(c => c.id), hidden);
    // Don't leave the list sorted by a column that is no longer shown
    if (!show && this.state.sortKey === id) this.setState({ sortKey: '', sortDir: 'asc' });
  }

  private _moveListColumn = (id: string, delta: -1 | 1): void => {
    const ids = this._getListColumns().map(c => c.id);
    const from = ids.indexOf(id);
    const to = from + delta;
    if (from < 0 || to < 0 || to >= ids.length) return;
    ids[from] = ids[to];
    ids[to] = id;
    const pref = this.props.listColumns;
    this._saveListColumns(ids, pref ? pref.hidden : []);
  }

  private _resetListColumns = (): void => {
    if (this.props.onListColumnsChange) this.props.onListColumnsChange(undefined);
  }

  private _toggleColumnsMenu = (): void => {
    this.setState(prev => ({ columnsOpen: !prev.columnsOpen }));
  }

  /** The "Columns" popover: show/hide and reorder the list columns. Saved per reader in this browser. */
  private _renderColumnsMenu(): React.ReactElement | null {
    if (!this.state.columnsOpen) return null;
    const columns = this._getListColumns();
    const hidden = this.props.listColumns ? this.props.listColumns.hidden : [];
    const moveBtn = (glyph: string, label: string, disabled: boolean, onClick: () => void): React.ReactElement => (
      <button
        type="button" onClick={onClick} disabled={disabled} title={label} aria-label={label}
        style={{ width: 26, height: 26, border: '1px solid #c8c6c4', borderRadius: 2, background: '#fff', fontSize: 11, lineHeight: 1,
                 color: '#605e5c', opacity: disabled ? 0.4 : 1, cursor: disabled ? 'default' : 'pointer' }}
      >{glyph}</button>
    );
    return (
      <Callout
        target={this._columnsBtnRef.current}
        onDismiss={() => this.setState({ columnsOpen: false })}
        directionalHint={DirectionalHint.bottomRightEdge}
        setInitialFocus
        role="dialog"
        ariaLabel={strings.Directory_ColumnsTitle}
      >
        <div style={{ padding: 12, minWidth: 260, maxWidth: 340, fontFamily: 'inherit', color: '#323130' }}>
          <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 2 }}>{strings.Directory_ColumnsTitle}</div>
          <div style={{ fontSize: 12, color: '#605e5c', marginBottom: 8 }}>{strings.Directory_ColumnsHint}</div>
          <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
            {columns.map((c, i) => (
              <div key={c.id} style={{ display: 'flex', alignItems: 'center', gap: 6, border: '1px solid #edebe9', borderRadius: 4, padding: '4px 8px' }}>
                <label style={{ flex: 1, minWidth: 0, display: 'flex', alignItems: 'center', gap: 6, fontSize: 13, cursor: 'pointer' }}>
                  <input type="checkbox" checked={hidden.indexOf(c.id) < 0} onChange={e => this._toggleListColumn(c.id, e.target.checked)} />
                  <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{c.label}</span>
                </label>
                {moveBtn('▲', formatString(strings.Directory_ColumnsMoveUp, { name: c.label }), i === 0, () => this._moveListColumn(c.id, -1))}
                {moveBtn('▼', formatString(strings.Directory_ColumnsMoveDown, { name: c.label }), i === columns.length - 1, () => this._moveListColumn(c.id, 1))}
              </div>
            ))}
          </div>
          <button
            type="button" onClick={this._resetListColumns} disabled={!this.props.listColumns}
            style={{ display: 'block', margin: '10px 0 0', padding: 0, border: 0, background: 'none', fontSize: 13, color: '#0078d4',
                     textDecoration: this.props.listColumns ? 'underline' : 'none', opacity: this.props.listColumns ? 1 : 0.5,
                     cursor: this.props.listColumns ? 'pointer' : 'default' }}
          >{strings.Directory_ColumnsReset}</button>
        </div>
      </Callout>
    );
  }

  /** One list cell for a column id (see IListColumn). */
  private _renderListCell(id: string, user: IGraphUser): React.ReactElement {
    switch (id) {
      case 'jobTitle':
        return <td className={styles.listTd}><span className={styles.listCell}>{user.jobTitle || '—'}</span></td>;
      case 'department':
        return <td className={styles.listTd}><span className={styles.listCell}>{user.department || '—'}</span></td>;
      case 'office':
        return <td className={styles.listTd}><span className={styles.listCell}>{user.officeLocation || '—'}</span></td>;
      case 'email':
        return (
          <td className={styles.listTd}>
            {user.mail
              ? <a href={`mailto:${user.mail}`} className={styles.listLink}>{user.mail}</a>
              : <span className={styles.listCell}>—</span>}
          </td>
        );
      case 'phone': {
        const phone = this._getPhone(user);
        return (
          <td className={styles.listTd}>
            {phone
              ? <a href={`tel:${phone}`} className={styles.listLink}>{phone}</a>
              : <span className={styles.listCell}>—</span>}
          </td>
        );
      }
      default: {
        const attr = this._getDirectoryAttributes().filter(a => 'attr:' + a.id === id)[0];
        const value = attr ? this._getFieldValue(user, attr) : '';
        const href = attr ? this._fieldHref(attr, value) : undefined;
        return (
          <td className={styles.listTd}>
            {value
              ? (href
                ? <a href={href} className={styles.listLink}>{value}</a>
                : <span className={styles.listCustomAttrCell} title={value}>{value}</span>)
              : <span className={styles.listCell}>—</span>}
          </td>
        );
      }
    }
  }

  /** A sortable list column header. */
  private _renderSortableTh(key: string, label: string, title?: string): React.ReactElement {
    const { sortKey, sortDir } = this.state;
    const active = sortKey === key;
    return (
      <th
        scope="col"
        className={styles.listTh}
        title={title}
        aria-sort={active ? (sortDir === 'asc' ? 'ascending' : 'descending') : 'none'}
      >
        <button type="button" className={styles.listSortBtn} onClick={() => this._toggleSort(key)}>
          {label}
          <span className={styles.listSortIcon} aria-hidden="true">{active ? (sortDir === 'asc' ? '▲' : '▼') : ''}</span>
        </button>
      </th>
    );
  }

  private _cancelSearchDebounce(): void {
    if (this._searchDebounce !== null) {
      window.clearTimeout(this._searchDebounce);
      this._searchDebounce = null;
    }
  }

  private _selectLetter = (letter: string): void => {
    this._cancelSearchDebounce();
    this.setState({ selectedLetter: letter, searchInput: '', searchQuery: '', currentPage: 1 });
  }

  private _onSearch = (value: string): void => {
    const v = value || '';
    this._cancelSearchDebounce();
    // The input updates immediately; the (potentially large) filter waits
    // until typing pauses. Clearing the box applies at once.
    if (!v.trim()) {
      this.setState({ searchInput: v, searchQuery: '', selectedLetter: 'All', currentPage: 1 });
      return;
    }
    this.setState({ searchInput: v });
    this._searchDebounce = window.setTimeout(() => {
      this._searchDebounce = null;
      if (this._mounted) this.setState({ searchQuery: v, selectedLetter: 'All', currentPage: 1 });
    }, SEARCH_DEBOUNCE_MS);
  }

  private _clearFilters = (): void => {
    this._cancelSearchDebounce();
    this.setState({
      selectedDepartments: [], selectedOffice: '', fieldFilters: {},
      selectedLetter: 'All', searchInput: '', searchQuery: '', currentPage: 1,
    });
  }

  private _setViewMode = (mode: ViewMode): void => {
    try { localStorage.setItem(viewModeKey(this.props.instanceId), mode); } catch { /* ignore */ }
    this.setState({ viewMode: mode, columnsOpen: false });
  }

  private _goToPage = (page: number): void => {
    this.setState({ currentPage: page }, () => {
      const grid = this._gridRef.current;
      if (grid) grid.scrollTop = 0;
      // Bring the top of the directory back into view when the user paged
      // from further down (e.g. the bottom pagination bar)
      const el = this._containerRef.current;
      if (!el) return;
      let top = el.getBoundingClientRect().top;
      let scrollParent = el.parentElement;
      while (scrollParent && scrollParent !== document.body) {
        const oy = window.getComputedStyle(scrollParent).overflowY;
        if ((oy === 'auto' || oy === 'scroll') && scrollParent.scrollHeight > scrollParent.clientHeight) break;
        scrollParent = scrollParent.parentElement;
      }
      const parentTop = scrollParent && scrollParent !== document.body
        ? Math.max(0, scrollParent.getBoundingClientRect().top)
        : 0;
      top -= parentTop;
      if (top < 0 && el.scrollIntoView) el.scrollIntoView({ block: 'start' });
    });
  }

  /* ── Render helpers ── */

  private _renderPresence(userId: string, small?: boolean): React.ReactElement | null {
    const s = this.state.presenceMap.get(userId);
    if (!s || s === 'Unknown') return null;
    const label = PRESENCE_LABEL[s] || s;
    return (
      <>
        <span
          className={styles.presenceDot}
          style={small ? { background: PRESENCE_COLOR[s], width: 10, height: 10 } : { background: PRESENCE_COLOR[s] }}
          aria-hidden="true"
          title={label}
        />
        <span className={styles.srOnly}>{formatString(strings.Directory_PresenceStatus, { status: label })}</span>
      </>
    );
  }

  private _renderAvatar(user: IGraphUser, imgClass: string, initialsClass: string): React.ReactElement {
    const photoUrl = this.state.photos[user.id] || null;
    return photoUrl
      ? (
        <img
          src={photoUrl}
          alt={user.displayName}
          className={imgClass}
          loading="lazy"
          onError={() => this._onPhotoError(user.id)}
        />
      )
      : <div className={initialsClass} aria-hidden="true">{getInitials(user.displayName)}</div>;
  }

  private _teamsChatUrl(mail: string): string {
    return `https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(mail)}`;
  }

  /** "More contact options" menu: call, schedule, vCard, profile card. */
  private _renderContactMenu(user: IGraphUser, className: string): React.ReactElement | null {
    const items: IContextualMenuProps['items'] = [];
    if (user.mail) {
      items.push(
        { key: 'call', text: strings.Directory_ActionTeamsCall, iconProps: { iconName: 'Phone' },
          href: teamsCallUrl(user.mail), target: '_blank' },
        { key: 'meet', text: strings.Directory_ActionScheduleMeeting, iconProps: { iconName: 'Calendar' },
          href: teamsMeetingUrl(user.mail), target: '_blank' },
      );
    }
    items.push({ key: 'vcard', text: strings.Directory_ActionDownloadVCard, iconProps: { iconName: 'ContactCard' },
      onClick: () => downloadVCard(user) });
    const profile = profileUrl(user);
    if (profile) {
      items.push({ key: 'profile', text: strings.Directory_ActionOpenProfile, iconProps: { iconName: 'Contact' },
        href: profile, target: '_blank' });
    }
    return (
      <IconButton
        className={className}
        iconProps={{ iconName: 'More' }}
        title={strings.Directory_ContactOptions}
        ariaLabel={formatString(strings.Directory_ContactOptionsFor, { name: user.displayName })}
        menuProps={{ items }}
        menuIconProps={{ iconName: '' }}
      />
    );
  }

  private _renderCardGrid(paged: IGraphUser[]): React.ReactElement {
    const { cardSize } = this.props;
    const { showEmail, showPhone, showDepartment, showOffice } = this._fixedFieldFlags();
    const dirAttrs = this._getDirectoryAttributes();

    return (
      <div ref={this._gridRef} className={`${styles.grid} ${styles[`size_${cardSize}`]}`}>
        {paged.map(user => {
          const phone = this._getPhone(user);
          // Resolve each configured field once; the empty ones don't render
          const visibleAttrs = dirAttrs
            .map(attr => ({ attr, value: this._getFieldValue(user, attr) }))
            .filter(f => !!f.value);
          const hasDetails =
            (showDepartment && !!user.department) ||
            (showOffice && !!user.officeLocation) ||
            (showEmail && !!user.mail) ||
            (showPhone && !!phone) ||
            visibleAttrs.length > 0;
          return (
            <div key={user.id} className={styles.card}>
              <div className={styles.cardHeader}>
                <div className={styles.avatarWrap}>
                  {this._renderAvatar(user, styles.avatar, styles.initials)}
                  {this._renderPresence(user.id)}
                </div>
                <div className={styles.cardBody}>
                  <div className={styles.userName}>{user.displayName}</div>
                  {user.jobTitle && <div className={styles.jobTitle}>{user.jobTitle}</div>}
                  <div className={styles.statusBadges}>
                    {user.accountEnabled === false && (
                      <span className={`${styles.statusBadge} ${styles.statusDisabled}`}>{strings.Directory_StatusDisabled}</span>
                    )}
                    {user.userType === 'Guest' && (
                      <span className={`${styles.statusBadge} ${styles.statusGuest}`}>{strings.Directory_StatusGuest}</span>
                    )}
                    {user.isExternal && this.context && (
                      <span className={styles.statusBadge} style={EXTERNAL_BADGE}>{strings.Directory_StatusExternal}</span>
                    )}
                  </div>
                </div>
                {user.mail && (
                  <a
                    href={this._teamsChatUrl(user.mail)}
                    target="_blank" rel="noopener noreferrer"
                    className={styles.chatBtn} title={strings.Directory_ChatInTeams}
                    aria-label={formatString(strings.Directory_ChatWithInTeams, { name: user.displayName })}
                    onClick={e => e.stopPropagation()}
                  >
                    <Icon iconName="Chat" aria-hidden="true" />
                  </a>
                )}
                {this._renderContactMenu(user, styles.chatBtn)}
              </div>
              {hasDetails && (
                <div className={styles.cardDetails}>
                  {showDepartment && user.department && (
                    <div className={styles.detail}>
                      <Icon iconName="Work" className={styles.detailIcon} />
                      <span>{user.department}</span>
                    </div>
                  )}
                  {showOffice && user.officeLocation && (
                    <div className={styles.detail}>
                      <Icon iconName="POI" className={styles.detailIcon} />
                      <span>{user.officeLocation}</span>
                    </div>
                  )}
                  {showEmail && user.mail && (
                    <div className={styles.detail}>
                      <Icon iconName="Mail" className={styles.detailIcon} />
                      <a href={`mailto:${user.mail}`} className={styles.link}>{user.mail}</a>
                    </div>
                  )}
                  {showPhone && phone && (
                    <div className={styles.detail}>
                      <Icon iconName="Phone" className={styles.detailIcon} />
                      <a href={`tel:${phone}`} className={styles.link}>{phone}</a>
                    </div>
                  )}
                  {visibleAttrs.map(({ attr, value }) => {
                    const href = this._fieldHref(attr, value);
                    return (
                      <div className={styles.detail} key={attr.id} title={attr.label}>
                        <Icon iconName={this._fieldIcon(attr)} className={styles.detailIcon} />
                        {href
                          ? <span>{attr.label}: <a href={href} className={styles.link}>{value}</a></span>
                          : <span>{attr.label}: {value}</span>}
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          );
        })}
      </div>
    );
  }

  private _renderListView(paged: IGraphUser[]): React.ReactElement {
    // The columns between the (always shown) name and chat button: the defaults, or the reader's own choice
    const columns = this._getVisibleListColumns();

    return (
      <div className={styles.listScroll}>
      <table className={styles.listTable}>
        <thead>
          <tr className={styles.listHead}>
            {this._renderSortableTh('name', strings.Directory_ColumnName)}
            {columns.map(c => (
              <React.Fragment key={c.id}>{this._renderSortableTh(c.id, c.label, c.title)}</React.Fragment>
            ))}
            <th scope="col" className={styles.listTh}><span className={styles.srOnly}>{strings.Directory_ColumnChat}</span></th>
          </tr>
        </thead>
        <tbody>
          {paged.map(user => {
            return (
              <tr key={user.id} className={styles.listRow}>
                <td className={styles.listTd}>
                  <div className={styles.listNameCell}>
                    <div className={styles.listAvatarWrap}>
                      {this._renderAvatar(user, styles.listAvatar, styles.listInitials)}
                      {this._renderPresence(user.id, true)}
                    </div>
                    <span className={styles.listName}>{user.displayName}</span>
                    {user.accountEnabled === false && (
                      <span className={`${styles.statusBadge} ${styles.statusDisabled}`}>{strings.Directory_StatusDisabled}</span>
                    )}
                    {user.userType === 'Guest' && (
                      <span className={`${styles.statusBadge} ${styles.statusGuest}`}>{strings.Directory_StatusGuest}</span>
                    )}
                    {user.isExternal && this.context && (
                      <span className={styles.statusBadge} style={EXTERNAL_BADGE}>{strings.Directory_StatusExternal}</span>
                    )}
                  </div>
                </td>
                {columns.map(c => (
                  <React.Fragment key={c.id}>{this._renderListCell(c.id, user)}</React.Fragment>
                ))}
                <td className={styles.listTd}>
                  {user.mail && (
                    <a
                      href={this._teamsChatUrl(user.mail)}
                      target="_blank" rel="noopener noreferrer"
                      className={styles.listChatBtn} title={strings.Directory_ChatInTeams}
                      aria-label={formatString(strings.Directory_ChatWithInTeams, { name: user.displayName })}
                    >
                      <Icon iconName="Chat" aria-hidden="true" />
                    </a>
                  )}
                  {this._renderContactMenu(user, styles.listChatBtn)}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
      </div>
    );
  }

  private _renderPager(safePage: number, totalPages: number): React.ReactElement {
    return (
      <>
        <button
          className={styles.pageBtn}
          onClick={() => this._goToPage(Math.max(1, safePage - 1))}
          disabled={safePage === 1}
          aria-label={strings.Directory_PreviousPageAria}
        >
          <Icon iconName="ChevronLeft" aria-hidden="true" /> {strings.Directory_PrevPage}
        </button>
        <span className={styles.pageInfo}>{safePage} / {totalPages}</span>
        <button
          className={styles.pageBtn}
          onClick={() => this._goToPage(Math.min(totalPages, safePage + 1))}
          disabled={safePage === totalPages}
          aria-label={strings.Directory_NextPageAria}
        >
          {strings.Directory_NextPage} <Icon iconName="ChevronRight" aria-hidden="true" />
        </button>
      </>
    );
  }

  public render(): React.ReactElement {
    const { isLoading, error, selectedLetter, currentPage, searchInput,
            viewMode, selectedDepartments, selectedOffice, fieldFilters } = this.state;
    const { pageSize } = this.props;

    if (isLoading) return (
      <div className={styles.centered}><Spinner size={SpinnerSize.large} label={strings.Directory_LoadingLabel} /></div>
    );

    if (error) return (
      <div className={styles.errorMsg}><Icon iconName="Warning" /><span>{error}</span></div>
    );

    this._ensureOptions();
    const deptOptions = this._deptOptions;
    const officeOptions = this._officeOptions;
    const filtered = this._getFilteredUsers();
    const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
    const safePage = Math.min(currentPage, totalPages);
    const paged = filtered.slice((safePage - 1) * pageSize, safePage * pageSize);

    const filterAttrs = this._getFilterableAttributes();
    const activeFilters = (selectedDepartments.length ? 1 : 0) + (selectedOffice ? 1 : 0) +
      filterAttrs.filter(a => (fieldFilters[a.id] || []).length > 0).length;
    const hasSearch = !!searchInput.trim();
    const anythingToClear = activeFilters > 0 || selectedLetter !== 'All' || hasSearch;

    const THEME_CLASS: Partial<Record<string, string>> = {
      minimal: styles.themeMinimal,
      corporate: styles.themeCorporate,
      dark: styles.themeDark,
      custom: styles.themeCustom,
    };
    const themeClass = THEME_CLASS[this.props.theme] || '';
    const customStyle = this.props.theme === 'custom'
      ? getAccentCssVars(this.props.accentColor)
      : undefined;

    return (
      <div ref={this._containerRef} className={[styles.container, themeClass].filter(Boolean).join(' ')} style={customStyle}>

        {/* ── Top bar: search + filters + view toggle ── */}
        <div className={styles.toolbar}>
          <SearchBox
            placeholder={strings.Directory_SearchPlaceholder}
            ariaLabel={strings.Directory_SearchAria}
            value={searchInput}
            onChange={(_, v) => this._onSearch(v || '')}
            className={styles.searchBox}
            underlined
          />

          {this.props.showDeptFilter !== false && deptOptions.length > 1 && (
            <Dropdown
              multiSelect
              placeholder={strings.Directory_ColumnDepartment}
              ariaLabel={strings.Directory_FilterByDepartmentAria}
              selectedKeys={selectedDepartments}
              options={deptOptions}
              onChange={(_, o) => {
                if (!o) return;
                const key = o.key as string;
                this.setState(prev => ({
                  selectedDepartments: o.selected
                    ? [...prev.selectedDepartments, key]
                    : prev.selectedDepartments.filter(k => k !== key),
                  currentPage: 1,
                }));
              }}
              className={styles.filterDropdown}
            />
          )}

          {filterAttrs.map(attr => {
            const opts = this._fieldOptions[attr.id] || [];
            if (opts.length < 2) return null;
            return (
              <Dropdown
                key={attr.id}
                multiSelect
                placeholder={attr.label}
                ariaLabel={formatString(strings.Directory_FilterByFieldAria, { field: attr.label })}
                selectedKeys={fieldFilters[attr.id] || []}
                options={opts}
                onChange={(_, o) => {
                  if (!o) return;
                  const key = o.key as string;
                  this.setState(prev => {
                    const cur = prev.fieldFilters[attr.id] || [];
                    return {
                      fieldFilters: { ...prev.fieldFilters, [attr.id]: o.selected ? [...cur, key] : cur.filter(k => k !== key) },
                      currentPage: 1,
                    };
                  });
                }}
                className={styles.filterDropdown}
              />
            );
          })}

          {this.props.showOfficeFilter !== false && officeOptions.length > 2 && (
            <Dropdown
              placeholder={strings.Directory_ColumnOffice}
              ariaLabel={strings.Directory_FilterByOfficeAria}
              selectedKey={selectedOffice}
              options={officeOptions}
              onChange={(_, o) => o && this.setState({ selectedOffice: o.key as string, currentPage: 1 })}
              className={styles.filterDropdown}
            />
          )}

          {anythingToClear && (
            <button className={styles.clearBtn} onClick={this._clearFilters} title={strings.Directory_ClearSearchTitle}>
              <Icon iconName="Cancel" aria-hidden="true" /> {strings.Directory_ClearButton}
            </button>
          )}

          {this.props.allowCsvExport !== false && (
            <button
              className={styles.exportExcelBtn}
              onClick={() => this.exportExcel()}
              disabled={filtered.length === 0}
              title={strings.Directory_ExportCsvTitle}
            >
              <Icon iconName="Download" aria-hidden="true" />
              <span>{strings.Directory_ExportCsvButton}</span>
            </button>
          )}

          {/* List view only: choose and reorder the columns (saved for this reader) */}
          {viewMode === 'list' && (
            <button
              ref={this._columnsBtnRef}
              type="button"
              className={styles.exportExcelBtn}
              onClick={this._toggleColumnsMenu}
              aria-haspopup="dialog"
              aria-expanded={this.state.columnsOpen}
              title={strings.Directory_ColumnsTitle}
            >
              <Icon iconName="ColumnOptions" aria-hidden="true" />
              <span>{strings.Directory_ColumnsButton}</span>
            </button>
          )}
          {viewMode === 'list' && this._renderColumnsMenu()}

          <div className={styles.viewToggle} role="group" aria-label={strings.Directory_ViewModeAria}>
            <button
              className={`${styles.viewBtn} ${viewMode === 'card' ? styles.viewBtnActive : ''}`}
              onClick={() => this._setViewMode('card')}
              title={strings.Directory_CardViewTitle}
              aria-label={strings.Directory_CardViewTitle}
              aria-pressed={viewMode === 'card'}
            >
              <Icon iconName="GridViewMedium" aria-hidden="true" />
            </button>
            <button
              className={`${styles.viewBtn} ${viewMode === 'list' ? styles.viewBtnActive : ''}`}
              onClick={() => this._setViewMode('list')}
              title={strings.Directory_ListViewTitle}
              aria-label={strings.Directory_ListViewTitle}
              aria-pressed={viewMode === 'list'}
            >
              <Icon iconName="BulletedList" aria-hidden="true" />
            </button>
          </div>
        </div>

        {/* ── Alphabet bar ── */}
        <div className={styles.alphabetBar} role="toolbar" aria-label={strings.Directory_AlphabetFilterAria}>
          {ALPHABET.map(letter => {
            const isActive = selectedLetter === letter && !hasSearch;
            return (
              <button
                key={letter}
                className={`${styles.letterBtn} ${isActive ? styles.active : ''}`}
                onClick={() => this._selectLetter(letter)}
                aria-pressed={isActive}
                title={letter === 'All' ? strings.Directory_ShowAllTitle : letter === OTHER_BUCKET ? strings.Directory_OtherLettersTitle : formatString(strings.Directory_FilterByLetterTitle, { letter })}
              >
                {letter}
              </button>
            );
          })}
          <button
            className={styles.letterBtn}
            style={{ marginLeft: 'auto', width: 'auto', padding: '0 10px' }}
            onClick={() => this.props.onAlphabetFieldChange(this.props.alphabetFilterField === 'firstName' ? 'lastName' : 'firstName')}
            title={strings.Settings_AlphabetFilterByLabel}
            aria-label={`${strings.Settings_AlphabetFilterByLabel}: ${this.props.alphabetFilterField === 'firstName' ? strings.Settings_AlphabetFirstName : strings.Settings_AlphabetLastName}`}
          >
            {this.props.alphabetFilterField === 'firstName' ? strings.Settings_AlphabetFirstName : strings.Settings_AlphabetLastName}
          </button>
        </div>

        {/* ── Result count + top pagination ── */}
        <div className={styles.resultMeta}>
          <span aria-live="polite">
            {filtered.length} {filtered.length === 1 ? strings.Directory_ResultCountSingular : strings.Directory_ResultCountPlural}
            {totalPages > 1 && formatString(strings.Directory_PageOf, { page: safePage, totalPages })}
            {activeFilters > 0 && (
              <span className={styles.filterBadge}>
                {formatString(activeFilters > 1 ? strings.Directory_FilterActivePlural : strings.Directory_FilterActiveSingular, { count: activeFilters })}
              </span>
            )}
          </span>
          {totalPages > 1 && (
            <div className={styles.paginationInline}>
              {this._renderPager(safePage, totalPages)}
            </div>
          )}
        </div>

        {/* ── Content ── */}
        {viewMode === 'card' ? this._renderCardGrid(paged) : this._renderListView(paged)}

        {filtered.length === 0 && (
          <div className={styles.noResults}>
            <Icon iconName="SearchIssue" />
            <span>{strings.Directory_NoResults}</span>
            {anythingToClear && (
              <button className={styles.clearBtn} onClick={this._clearFilters}>{strings.Directory_ClearFiltersButton}</button>
            )}
          </div>
        )}

        {/* ── Bottom pagination ── */}
        {totalPages > 1 && (
          <nav className={styles.pagination} aria-label={strings.Directory_PaginationAria}>
            {this._renderPager(safePage, totalPages)}
          </nav>
        )}
      </div>
    );
  }
}
