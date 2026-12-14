import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
// Type-only: erased at compile time, so sp-component-base is not a runtime import
import type { IReadonlyTheme } from '@microsoft/sp-component-base';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneCustomFieldProps,
  IPropertyPaneField,
  PropertyPaneFieldType,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneSlider,
  PropertyPaneToggle,
  PropertyPaneChoiceGroup,
} from '@microsoft/sp-property-pane';

import { SmartOrgChart } from './components/SmartOrgChart';
import { ISmartOrgChartProps, OrgChartTheme } from './components/ISmartOrgChartProps';
import { DEMO_CEO_EMAIL } from '../../services/MockGraphService';
import { BUILTIN_CARD_FIELDS, CUSTOM_ATTRIBUTE_ALLOWED_FIELDS, ICustomAttributeConfig, IExternalPersonConfig, isExtensionAttributeField, isValidCustomAttributeField } from '../../services/GraphService';
import { IExternalPeopleReport, CSV_PERSON_ID_PREFIX } from '../../services/ExternalPeopleCsvService';
import { DEFAULT_ACCENT, normalizeHex, hexToRgb, rgbToHex, contrastRatio, getContrastText, ensureReadable } from './components/colorUtils';
import { formatString } from './components/localeUtils';
import { MAX_CHART_CARD_FIELDS, PROFILE_CARD_BUILTIN_FIELDS, applyFieldOrder, enabledCardFields } from './components/cardFields';
import * as strings from 'SmartOrgChartWebPartStrings';

type ChangeCallback = ((targetProperty?: string, newValue?: any) => void) | undefined;

/**
 * State kept for a custom property pane field whose DOM is built once.
 * SPFx calls onRender again on every pane refresh; rebuilding the inputs then
 * would destroy focus and any in-progress drag, so later calls only re-sync.
 */
interface ICustomFieldHandle {
  changeCallback: ChangeCallback;
  sync: () => void;
  dispose: () => void;
}

// Property pane fields whose value changes the pane's structure (conditional
// fields) or the value of another field. Only these need a pane refresh.
const PANE_STRUCTURE_PROPS = ['theme', 'useDemoData'];

// Cap on admin-configured custom attributes — keeps the pane usable and bounds
// the extra columns/fields the Directory and Org Chart would otherwise render.
const MAX_CUSTOM_ATTRIBUTES = 20;

// How long the CSV link field waits after the last keystroke before applying it
const CSV_TYPING_PAUSE_MS = 700;

export interface ISmartOrgChartWebPartProps {
  defaultView: 'directory' | 'orgchart';
  topLevelUser: string;
  levelsBelow: number;
  pageSize: number;
  useDemoData: boolean;
  // Branding
  companyName: string;
  logoUrl: string;
  directoryLabel: string;
  orgChartLabel: string;
  // Visual style (admin-controlled)
  theme: OrgChartTheme;
  accentColor: string;
  defaultLayout: 'drill' | 'vertical' | 'horizontal';
  // Feature flags
  enableFindMe: boolean;
  // Download buttons (PDF / CSV / image)
  allowPdfDownload: boolean;
  allowCsvDownload: boolean;
  allowImageDownload: boolean;
  enableLayoutToggle: boolean;
  enableStats: boolean;
  enableDeptFilter: boolean;
  enableUserFilter: boolean;
  // Directory toolbar filters
  enableDirectoryDeptFilter: boolean;
  enableDirectoryOfficeFilter: boolean;
  defaultZoom: number;
  defaultFontScale: number;
  // Data
  dataSource: 'auto' | 'graph' | 'search';
  dottedLineAttribute: string;
  // Admin-configured Entra ID attributes to surface in the Directory / Org Chart.
  // Graph only — SharePoint Search has no generic way to read them.
  customAttributes: ICustomAttributeConfig[];
  // Optional separate order (customAttributes ids) for the profile card. Absent or empty:
  // the card follows the order of customAttributes.
  profileFieldOrder?: string[];
  // People who are not in the Microsoft 365 directory (contractors, partners, vacancies):
  // added inline here and/or read from a CSV file in a document library on the site
  externalPeople: IExternalPersonConfig[];
  externalPeopleCsvUrl: string;
  showExternalBadge: boolean;
  // User filters
  excludedAccounts: string;
  restrictToTenantDomain: boolean;
  hideGuestUsers: boolean;
  hideDisabledAccounts: boolean;
  hideNoJobTitle: boolean;
  hideNoDepartment: boolean;
  onlyLicensedUsers: boolean;
}

export default class SmartOrgChartWebPart extends BaseClientSideWebPart<ISmartOrgChartWebPartProps> {
  // SPFx can call render (and onThemeChanged, if it is ever overridden) before
  // onInit has run, while this.properties/this.context are not yet usable.
  // Any future onThemeChanged override must also return early until this is set.
  private _isInitialized = false;
  // Latest SharePoint/Teams theme variant. Stored by onThemeChanged, which SPFx
  // calls BEFORE onInit — so that hook may only store it, never render.
  private _themeVariant: IReadonlyTheme | undefined;
  // A Map (not a WeakMap) so onDispose can dispose every open field — pending
  // timers included — if the web part goes away while the pane is open. Entries
  // are removed by _disposeCustomField when SPFx disposes the field itself.
  private _customFields: Map<HTMLElement, ICustomFieldHandle> = new Map();
  // How external people resolved in the chart; shown in the property pane
  private _externalReport: IExternalPeopleReport | undefined;

  protected async onInit(): Promise<void> {
    const p = this.properties;
    // Feature flag defaults
    if (p.enableFindMe       === undefined) p.enableFindMe       = true;
    if (p.allowPdfDownload   === undefined) p.allowPdfDownload   = true;
    if (p.allowCsvDownload   === undefined) p.allowCsvDownload   = true;
    if (p.allowImageDownload === undefined) p.allowImageDownload = true;
    if (p.enableLayoutToggle === undefined) p.enableLayoutToggle = true;
    if (p.enableStats        === undefined) p.enableStats        = true;
    if (p.enableDeptFilter   === undefined) p.enableDeptFilter   = true;
    if (p.enableUserFilter   === undefined) p.enableUserFilter   = true;
    if (p.enableDirectoryDeptFilter   === undefined) p.enableDirectoryDeptFilter   = true;
    if (p.enableDirectoryOfficeFilter === undefined) p.enableDirectoryOfficeFilter = true;
    // Visual style defaults
    if (p.theme         === undefined) p.theme         = 'modern';
    if (p.accentColor   === undefined) p.accentColor   = '#0078d4';
    if (p.defaultLayout === undefined) p.defaultLayout = 'vertical';
    if (p.defaultZoom      === undefined) p.defaultZoom      = 0;
    if (p.defaultFontScale === undefined) p.defaultFontScale = 1;
    // Branding defaults
    if (p.companyName === undefined) p.companyName = '';
    if (p.logoUrl     === undefined) p.logoUrl     = '';
    if (p.directoryLabel === undefined) p.directoryLabel = '';
    if (p.orgChartLabel  === undefined) p.orgChartLabel  = '';
    // Data source default
    if (p.dataSource  === undefined) p.dataSource  = 'auto';
    if (p.dottedLineAttribute === undefined) p.dottedLineAttribute = '';
    if (!Array.isArray(p.customAttributes)) p.customAttributes = [];
    // The cap is otherwise only enforced by the Add button, so a saved or imported
    // instance with more would render every one of them. Entries with an invalid
    // field stay (the pane flags them); they render nothing and are never fetched.
    if (p.customAttributes.length > MAX_CUSTOM_ATTRIBUTES) p.customAttributes = p.customAttributes.slice(0, MAX_CUSTOM_ATTRIBUTES);
    if (p.externalPeople     === undefined) p.externalPeople      = [];
    if (p.externalPeopleCsvUrl === undefined) p.externalPeopleCsvUrl = '';
    if (p.showExternalBadge   === undefined) p.showExternalBadge   = true;
    // User filter defaults
    if (p.excludedAccounts       === undefined) p.excludedAccounts       = '';
    if (p.restrictToTenantDomain === undefined) p.restrictToTenantDomain = false;
    if (p.hideGuestUsers         === undefined) p.hideGuestUsers         = true;
    if (p.hideDisabledAccounts   === undefined) p.hideDisabledAccounts   = true;
    if (p.hideNoJobTitle         === undefined) p.hideNoJobTitle         = false;
    if (p.hideNoDepartment       === undefined) p.hideNoDepartment       = false;
    // Off for instances saved before this option existed (their directory must not change
    // on upgrade); the manifest turns it on for newly added web parts
    if (p.onlyLicensedUsers      === undefined) p.onlyLicensedUsers      = false;
    await super.onInit();
    if (p.useDemoData && !p.topLevelUser) p.topLevelUser = DEMO_CEO_EMAIL;
    this._isInitialized = true;
  }

  // The pane is reactive, so SPFx re-renders the web part after every change
  // on its own — no explicit render() here. The pane itself is only refreshed
  // when the change affects which fields are shown or another field's value.
  protected onPropertyPaneFieldChanged(propertyPath: string, _oldValue: any, newValue: any): void {
    // Give first-time editors a working example immediately: turning on Use
    // Demo Data fills in the Top-Level User field with the demo CEO, unless
    // the admin has already configured a real one.
    if (propertyPath === 'useDemoData' && newValue === true && !this.properties.topLevelUser) {
      this.properties.topLevelUser = DEMO_CEO_EMAIL;
    }
    if (PANE_STRUCTURE_PROPS.indexOf(propertyPath) >= 0) {
      this.context.propertyPane.refresh();
    }
  }

  // Follows a dark SharePoint section or a Teams dark/contrast theme. SPFx raises the
  // first change before onInit, when this.properties/this.context aren't usable yet:
  // store the theme and stop — SPFx renders once onInit resolves, using it.
  protected onThemeChanged(theme: IReadonlyTheme | undefined): void {
    this._themeVariant = theme;
    if (!this._isInitialized) return;
    this.render();
  }

  public render(): void {
    // Must be the first statement: nothing may read this.properties before onInit.
    if (!this._isInitialized) return;
    const element: React.ReactElement<ISmartOrgChartProps> = React.createElement(SmartOrgChart, {
      context: this.context,
      defaultView: this.properties.defaultView || 'directory',
      topLevelUser: this.properties.topLevelUser || '',
      levelsBelow: this.properties.levelsBelow || 3,
      pageSize: this.properties.pageSize || 50,
      useDemoData: this.properties.useDemoData || false,
      companyName: this.properties.companyName || '',
      logoUrl: this.properties.logoUrl || '',
      directoryLabel: this.properties.directoryLabel || '',
      orgChartLabel: this.properties.orgChartLabel || '',
      theme: this.properties.theme || 'modern',
      accentColor: this.properties.accentColor || '#0078d4',
      defaultLayout: this.properties.defaultLayout || 'vertical',
      defaultZoom: this.properties.defaultZoom ?? 0,
      defaultFontScale: this.properties.defaultFontScale || 1,
      enableFindMe: this.properties.enableFindMe !== false,
      allowPdfDownload: this.properties.allowPdfDownload !== false,
      allowCsvDownload: this.properties.allowCsvDownload !== false,
      allowImageDownload: this.properties.allowImageDownload !== false,
      enableLayoutToggle: this.properties.enableLayoutToggle !== false,
      enableStats: this.properties.enableStats !== false,
      enableDeptFilter: this.properties.enableDeptFilter !== false,
      enableUserFilter: this.properties.enableUserFilter !== false,
      enableDirectoryDeptFilter: this.properties.enableDirectoryDeptFilter !== false,
      enableDirectoryOfficeFilter: this.properties.enableDirectoryOfficeFilter !== false,
      dataSource: this.properties.dataSource || 'auto',
      dottedLineAttribute: this.properties.dottedLineAttribute || '',
      customAttributes: this.properties.customAttributes || [],
      profileFieldOrder: Array.isArray(this.properties.profileFieldOrder) ? this.properties.profileFieldOrder : undefined,
      externalPeople: this.properties.externalPeople || [],
      externalPeopleCsvUrl: this.properties.externalPeopleCsvUrl || '',
      showExternalBadge: this.properties.showExternalBadge !== false,
      onExternalPeopleStatus: this._onExternalPeopleStatus,
      onTopLevelUserChosen: this._onTopLevelUserChosen,
      hostIsInverted: !!this._themeVariant?.isInverted,
      // Defined only when the part is hosted in Teams (as a tab or personal app)
      isTeams: !!this.context.sdks?.microsoftTeams,
      excludedAccounts:       this.properties.excludedAccounts       || '',
      restrictToTenantDomain: this.properties.restrictToTenantDomain || false,
      hideGuestUsers:         this.properties.hideGuestUsers         ?? true,
      hideDisabledAccounts:   this.properties.hideDisabledAccounts   ?? true,
      hideNoJobTitle:         this.properties.hideNoJobTitle         || false,
      hideNoDepartment:       this.properties.hideNoDepartment       || false,
      onlyLicensedUsers:      this.properties.onlyLicensedUsers      || false,
    });

    ReactDom.render(element, this.domElement);
  }

  // The chart reports how external people resolved (CSV file problems, unmatched managers);
  // re-render the pane's fields so they show it.
  // The org chart's first-load setup form lets an editor pick the top-level user. Save the
  // choice into the web part properties (so the pane shows it and the page keeps it) -- but
  // only while editing, never for a reader who happens to see the form.
  private _onTopLevelUserChosen = (identifier: string): void => {
    if (this.displayMode !== DisplayMode.Edit || this.properties.topLevelUser) return;
    this.properties.topLevelUser = identifier;
    this.context.propertyPane.refresh();
  }

  private _onExternalPeopleStatus = (report: IExternalPeopleReport): void => {
    // Refreshing the pane re-collapses every accordion group, so only do it
    // when the status actually changed (the chart reports after every render).
    if (JSON.stringify(report) === JSON.stringify(this._externalReport)) return;
    this._externalReport = report;
    if (this.context.propertyPane.isPropertyPaneOpen()) this.context.propertyPane.refresh();
  };

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
    // Stop anything a still-open property pane field has pending (e.g. the CSV
    // link's typing timer) so it can't fire against a disposed web part
    this._customFields.forEach(handle => handle.dispose());
    this._customFields.clear();
  }

  /* ── Property pane validation ──────────────────────────────── */

  // Empty is valid (no logo). Accepted: https://…, http://…, or a path ("/sites/x/logo.png"
  // or "SiteAssets/logo.png"). Other schemes (data:, javascript:, ftp:) and spaces are not.
  private _validateLogoUrl(value: string): string {
    const v = (value || '').trim();
    if (!v) return '';
    if (/\s/.test(v)) return strings.PropertyPane_LogoUrl_Error;
    if (/^[a-z][a-z0-9+.-]*:/i.test(v) && !/^https?:\/\//i.test(v)) return strings.PropertyPane_LogoUrl_Error;
    return '';
  }

  // Empty is valid (no dotted-line manager). Otherwise extensionAttribute1–15, the
  // only place the part reads a secondary manager from.
  private _validateDottedLineAttribute(value: string): string {
    const v = (value || '').trim();
    if (!v) return '';
    return isExtensionAttributeField(v) ? '' : strings.PropertyPane_DottedLine_Error;
  }

  /* ── Custom property pane fields ───────────────────────────── */

  /**
   * A plain explanatory note for the property pane. PropertyPaneLabel renders SharePoint's semibold
   * label, which makes long help text look like a heading, so notes are regular-weight muted text.
   */
  private _noteField(key: string, text: string): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return {
      type: PropertyPaneFieldType.Custom,
      targetProperty: key,
      properties: {
        key,
        onRender: (elem: HTMLElement): void => {
          elem.textContent = '';
          const p = document.createElement('p');
          p.textContent = text;
          p.style.cssText = 'margin:0 0 4px;font-size:12px;font-weight:400;line-height:1.5;color:#605e5c;white-space:normal;';
          elem.appendChild(p);
        },
        onDispose: (elem: HTMLElement): void => { elem.textContent = ''; }
      }
    } as IPropertyPaneField<IPropertyPaneCustomFieldProps>;
  }

  private _disposeCustomField(elem: HTMLElement): void {
    const handle = this._customFields.get(elem);
    if (handle) handle.dispose();
    this._customFields.delete(elem);
    elem.innerHTML = '';
  }

  /** Returns true when the field was already built (its values were re-synced). */
  private _resyncCustomField(elem: HTMLElement, changeCallback: ChangeCallback): boolean {
    const handle = this._customFields.get(elem);
    if (!handle) return false;
    handle.changeCallback = changeCallback;
    handle.sync();
    return true;
  }

  private _fieldId(name: string): string {
    return `soc-${name}-${this.context.instanceId}`;
  }

  private _renderZoomField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    const label = document.createElement('label');
    label.textContent = `${strings.PropertyPane_DefaultZoom_Label} (%)`;
    const input = document.createElement('input');
    input.id = this._fieldId('defaultZoom');
    label.htmlFor = input.id;
    input.type = 'number';
    input.min = '1'; input.max = '100'; input.step = '1';
    input.style.cssText = 'display:block;width:100%;box-sizing:border-box;padding:6px;margin:6px 0 12px;';
    const autoLabel = document.createElement('label');
    const auto = document.createElement('input');
    auto.type = 'checkbox';
    autoLabel.appendChild(auto);
    autoLabel.appendChild(document.createTextNode(strings.PropertyPane_Zoom_Auto));
    const sync = (): void => {
      auto.checked = !(this.properties.defaultZoom > 0);
      input.disabled = auto.checked;
      input.value = String(Math.round((this.properties.defaultZoom || 1) * 100));
    };
    const update = (value: number): void => {
      const callback = this._customFields.get(elem)?.changeCallback;
      if (callback) callback('defaultZoom', value);
      sync();
    };
    const onInput = (): void => {
      if (input.value && input.checkValidity()) update(Number(input.value) / 100);
    };
    const onAuto = (): void => { update(auto.checked ? 0 : 1); };
    const onBlur = (): void => { sync(); };
    input.addEventListener('input', onInput);
    input.addEventListener('blur', onBlur);
    auto.addEventListener('change', onAuto);
    elem.appendChild(label); elem.appendChild(input); elem.appendChild(autoLabel);
    this._customFields.set(elem, { changeCallback, sync, dispose: () => {
      input.removeEventListener('input', onInput);
      input.removeEventListener('blur', onBlur);
      auto.removeEventListener('change', onAuto);
    } });
    sync();
  }

  private _renderAccentPicker(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    const mainId = this._fieldId('accent-hex');
    const errorId = this._fieldId('accent-error');
    const contrastId = this._fieldId('accent-contrast');
    const storedHex = (): string => normalizeHex(this.properties.accentColor) || DEFAULT_ACCENT;

    const label = document.createElement('label');
    label.textContent = strings.PropertyPane_AccentColor_Label;
    label.htmlFor = mainId;
    label.style.cssText = 'display:block;font-weight:600;font-size:14px;color:#323130;margin-bottom:8px;margin-top:4px;';
    elem.appendChild(label);

    const row1 = document.createElement('div');
    row1.style.cssText = 'display:flex;align-items:center;gap:8px;margin-bottom:8px;';

    const colorInput = document.createElement('input');
    colorInput.type = 'color';
    colorInput.id = this._fieldId('accent-swatch');
    colorInput.setAttribute('aria-label', strings.PropertyPane_AccentColor_PickerAriaLabel);
    colorInput.style.cssText = 'width:40px;height:32px;border:1px solid #c8c6c4;border-radius:2px;padding:1px;cursor:pointer;';

    const hexLabel = document.createElement('span');
    hexLabel.textContent = strings.PropertyPane_AccentColor_HexLabel;
    hexLabel.setAttribute('aria-hidden', 'true');
    hexLabel.style.cssText = 'font-size:12px;color:#605e5c;font-weight:600;';

    const hexInput = document.createElement('input');
    hexInput.type = 'text';
    hexInput.id = mainId;
    hexInput.maxLength = 9;
    hexInput.placeholder = DEFAULT_ACCENT;
    hexInput.setAttribute('aria-label', strings.PropertyPane_AccentColor_HexAriaLabel);
    hexInput.setAttribute('aria-describedby', `${errorId} ${contrastId}`);
    hexInput.spellcheck = false;
    hexInput.style.cssText = 'width:90px;padding:4px 8px;border:1px solid #c8c6c4;border-radius:2px;font-size:14px;font-family:monospace;letter-spacing:0.5px;';

    row1.appendChild(colorInput);
    row1.appendChild(hexLabel);
    row1.appendChild(hexInput);
    elem.appendChild(row1);

    const errorMsg = document.createElement('div');
    errorMsg.id = errorId;
    errorMsg.setAttribute('role', 'alert');
    errorMsg.style.cssText = 'font-size:12px;color:#a4262c;margin:-4px 0 8px;display:none;';
    elem.appendChild(errorMsg);

    const row2 = document.createElement('div');
    row2.style.cssText = 'display:flex;align-items:center;gap:6px;margin-bottom:4px;';

    const rgbSpan = document.createElement('span');
    rgbSpan.textContent = strings.PropertyPane_AccentColor_RgbLabel;
    rgbSpan.setAttribute('aria-hidden', 'true');
    rgbSpan.style.cssText = 'font-size:12px;color:#605e5c;font-weight:600;min-width:28px;';
    row2.appendChild(rgbSpan);

    const makeChannel = (ch: string, name: string): HTMLInputElement => {
      const inp = document.createElement('input');
      inp.id = this._fieldId(`accent-${ch.toLowerCase()}`);
      const lbl = document.createElement('label');
      lbl.textContent = ch;
      lbl.htmlFor = inp.id;
      lbl.style.cssText = 'font-size:12px;color:#605e5c;';
      inp.type = 'number'; inp.min = '0'; inp.max = '255';
      inp.setAttribute('aria-label', formatString(strings.PropertyPane_AccentColor_ChannelAriaLabel, { name }));
      inp.style.cssText = 'width:52px;padding:3px 4px;border:1px solid #c8c6c4;border-radius:2px;font-size:13px;text-align:center;';
      row2.appendChild(lbl);
      row2.appendChild(inp);
      return inp;
    };

    const rInput = makeChannel('R', 'Red');
    const gInput = makeChannel('G', 'Green');
    const bInput = makeChannel('B', 'Blue');
    elem.appendChild(row2);

    // Live contrast indicator — small and unobtrusive
    const contrast = document.createElement('div');
    contrast.id = contrastId;
    contrast.setAttribute('aria-live', 'polite');
    contrast.style.cssText = 'font-size:12px;color:#605e5c;margin-top:6px;line-height:1.4;';
    elem.appendChild(contrast);

    const showError = (msg: string): void => {
      hexInput.setAttribute('aria-invalid', 'true');
      hexInput.style.borderColor = '#a4262c';
      errorMsg.textContent = msg;
      errorMsg.style.display = 'block';
    };
    const clearError = (): void => {
      hexInput.removeAttribute('aria-invalid');
      hexInput.style.borderColor = '#c8c6c4';
      errorMsg.textContent = '';
      errorMsg.style.display = 'none';
    };

    const updateContrast = (hex: string): void => {
      // Contrast is symmetric: white text on the accent and the accent as
      // text on white have the same ratio, so one figure covers both.
      const ratio = contrastRatio('#ffffff', hex);
      const passes = ratio >= 4.5 ? strings.PropertyPane_AccentColor_PassesAA
        : ratio >= 3 ? strings.PropertyPane_AccentColor_LargeTextOnly
        : strings.PropertyPane_AccentColor_LowContrast;
      const notes: string[] = [formatString(strings.PropertyPane_AccentColor_ContrastWithWhite, { ratio: ratio.toFixed(2), passes })];
      if (getContrastText(hex) !== '#ffffff') {
        notes.push(strings.PropertyPane_AccentColor_DarkTextNote);
      }
      const readable = ensureReadable(hex);
      if (readable !== hex) {
        notes.push(formatString(strings.PropertyPane_AccentColor_DarkerShadeNote, { hex: readable }));
      }
      contrast.textContent = notes.join(' ');
    };

    const showValues = (hex: string, skip?: HTMLInputElement): void => {
      const rgb = hexToRgb(hex);
      if (skip !== colorInput) colorInput.value = hex;
      if (skip !== hexInput) hexInput.value = hex;
      if (skip !== rInput) rInput.value = String(rgb.r);
      if (skip !== gInput) gInput.value = String(rgb.g);
      if (skip !== bInput) bInput.value = String(rgb.b);
      updateContrast(hex);
    };

    // Commit to the web part — rAF-throttled so dragging the native color
    // picker re-renders the web part at most once per frame
    let rafId = 0;
    let pending: string | null = null;

    const handle: ICustomFieldHandle = {
      changeCallback,
      // Re-sync from the stored value without clobbering an input that has focus
      sync: () => {
        const active = document.activeElement as HTMLInputElement | null;
        const focused = active && elem.contains(active) ? active : undefined;
        showValues(storedHex(), focused);
      },
      dispose: () => { if (rafId !== 0) window.cancelAnimationFrame(rafId); rafId = 0; },
    };

    const flush = (): void => {
      rafId = 0;
      const value = pending;
      pending = null;
      if (value !== null && value !== this.properties.accentColor && handle.changeCallback) {
        // changeCallback sets this.properties.accentColor itself, so oldValue stays accurate
        handle.changeCallback('accentColor', value);
      }
    };
    const commit = (hex: string, immediate: boolean): void => {
      pending = hex;
      if (immediate) {
        if (rafId !== 0) window.cancelAnimationFrame(rafId);
        flush();
      } else if (rafId === 0) {
        rafId = window.requestAnimationFrame(flush);
      }
    };

    colorInput.addEventListener('input', () => {
      const hex = normalizeHex(colorInput.value);
      if (!hex) return;
      clearError();
      showValues(hex, colorInput);
      commit(hex, false);
    });
    colorInput.addEventListener('change', () => {
      const hex = normalizeHex(colorInput.value);
      if (hex) commit(hex, true);
    });

    // Set after an invalid entry is reverted, so the follow-up blur/change for
    // the same edit doesn't immediately hide the error message
    let reverted = false;
    const applyHexText = (): void => {
      if (reverted) return;
      const hex = normalizeHex(hexInput.value);
      if (!hex) {
        // Revert to the stored value rather than leaving an unusable entry behind
        const typed = hexInput.value.trim();
        showValues(storedHex());
        if (typed) {
          showError(formatString(strings.PropertyPane_AccentColor_InvalidHex, { typed }));
          reverted = true;
        } else {
          clearError();
        }
        return;
      }
      clearError();
      showValues(hex);
      commit(hex, true);
    };
    hexInput.addEventListener('input', () => { reverted = false; });
    hexInput.addEventListener('change', applyHexText);
    hexInput.addEventListener('blur', applyHexText);
    hexInput.addEventListener('keydown', (e: KeyboardEvent) => { if (e.key === 'Enter') applyHexText(); });

    const syncFromRgb = (): void => {
      const r = parseInt(rInput.value, 10);
      const g = parseInt(gInput.value, 10);
      const b = parseInt(bInput.value, 10);
      if (isNaN(r) || isNaN(g) || isNaN(b)) { showValues(storedHex()); return; }
      const hex = rgbToHex(r, g, b);
      clearError();
      showValues(hex);
      commit(hex, true);
    };
    rInput.addEventListener('change', syncFromRgb);
    gInput.addEventListener('change', syncFromRgb);
    bInput.addEventListener('change', syncFromRgb);

    this._customFields.set(elem, handle);
    showValues(storedHex());
  }

  private _renderPageSizeField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    const sliderId = this._fieldId('pagesize-slider');
    const clamp = (val: number): number => Math.max(10, Math.min(200, isNaN(val) ? 50 : val));
    const stored = (): number => clamp(this.properties.pageSize || 50);

    const label = document.createElement('label');
    label.textContent = strings.PropertyPane_PageSize_Label;
    label.htmlFor = sliderId;
    label.style.cssText = 'display:block;font-weight:600;font-size:14px;color:#323130;margin-bottom:8px;';

    const row = document.createElement('div');
    row.style.cssText = 'display:flex;align-items:center;gap:12px;';

    const slider = document.createElement('input');
    slider.type = 'range';
    slider.id = sliderId;
    slider.min = '10';
    slider.max = '200';
    slider.step = '1';
    slider.style.cssText = 'flex:1;accent-color:#0078d4;';

    const numInput = document.createElement('input');
    numInput.type = 'number';
    numInput.id = this._fieldId('pagesize-number');
    numInput.min = '10';
    numInput.max = '200';
    numInput.setAttribute('aria-label', strings.PropertyPane_PageSize_AriaLabel);
    numInput.style.cssText = 'width:64px;padding:4px 6px;border:1px solid #c8c6c4;border-radius:2px;font-size:14px;text-align:center;';

    let rafId = 0;
    let pending: number | null = null;

    const handle: ICustomFieldHandle = {
      changeCallback,
      sync: () => {
        const v = String(stored());
        if (document.activeElement !== slider) slider.value = v;
        if (document.activeElement !== numInput) numInput.value = v;
      },
      dispose: () => { if (rafId !== 0) window.cancelAnimationFrame(rafId); rafId = 0; },
    };

    const flush = (): void => {
      rafId = 0;
      const v = pending;
      pending = null;
      if (v !== null && v !== this.properties.pageSize && handle.changeCallback) {
        handle.changeCallback('pageSize', v);
      }
    };

    const set = (val: number, immediate: boolean): void => {
      const v = clamp(val);
      slider.value = String(v);
      numInput.value = String(v);
      pending = v;
      if (immediate) {
        if (rafId !== 0) window.cancelAnimationFrame(rafId);
        flush();
      } else if (rafId === 0) {
        rafId = window.requestAnimationFrame(flush);
      }
    };

    slider.addEventListener('input', () => set(parseInt(slider.value, 10), false));
    slider.addEventListener('change', () => set(parseInt(slider.value, 10), true));
    numInput.addEventListener('change', () => set(parseInt(numInput.value, 10), true));

    row.appendChild(slider);
    row.appendChild(numInput);
    elem.appendChild(label);
    elem.appendChild(row);

    this._customFields.set(elem, handle);
    handle.sync();
  }

  private _renderCustomAttributesField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    interface IRowRefs {
      row: HTMLElement;
      fieldInput: HTMLSelectElement;
      fieldError: HTMLDivElement;
      labelInput: HTMLInputElement;
      dirCheckbox: HTMLInputElement;
      chartCheckbox: HTMLInputElement;
      filterCheckbox: HTMLInputElement;
      cardsCheckbox: HTMLInputElement;
      // Refreshes the one-line 'Shown on: ...' summary under the field and label
      updateSummary: (cfg: ICustomAttributeConfig) => void;
      // Refreshes position-dependent text and enabled state after the list is reordered
      setPosition: (index: number, count: number) => void;
    }

    // Friendly name for a field in the picker and as the default display label.
    // Fields without one (Entra ID / extension attributes) use their Graph name.
    const builtInNames: { [field: string]: string } = {
      manager:           strings.CardField_Manager,
      mobilePhone:       strings.CardField_Mobile,
      businessPhone:     strings.CardField_BusinessPhone,
      department:        strings.CardField_Department,
      officeLocation:    strings.CardField_Office,
      mail:              strings.CardField_Email,
      userPrincipalName: strings.CardField_Username,
      directReports:     strings.CardField_DirectReports,
    };
    const defaultLabelFor = (field: string): string => builtInNames[field] || field;

    // The field picker: built-in fields, standard Entra ID attributes, extension attributes
    const buildFieldSelect = (): HTMLSelectElement => {
      const select = document.createElement('select');
      const addGroup = (title: string, fields: string[]): void => {
        const group = document.createElement('optgroup');
        group.label = title;
        fields.forEach(f => {
          const opt = document.createElement('option');
          opt.value = f;
          opt.textContent = builtInNames[f] ? `${builtInNames[f]} (${f})` : f;
          group.appendChild(opt);
        });
        select.appendChild(group);
      };
      const placeholder = document.createElement('option');
      placeholder.value = '';
      placeholder.textContent = strings.PropertyPane_CustomAttributes_FieldSelectPlaceholder;
      select.appendChild(placeholder);
      addGroup(strings.PropertyPane_CustomAttributes_GroupBuiltIn, BUILTIN_CARD_FIELDS);
      addGroup(strings.PropertyPane_CustomAttributes_GroupStandard, CUSTOM_ATTRIBUTE_ALLOWED_FIELDS);
      const ext: string[] = [];
      for (let i = 1; i <= 15; i++) ext.push('extensionAttribute' + i);
      addGroup(strings.PropertyPane_CustomAttributes_GroupExtension, ext);
      return select;
    };

    const heading = document.createElement('div');
    heading.textContent = strings.PropertyPane_CustomAttributes_Heading;
    heading.style.cssText = 'display:block;font-weight:600;font-size:14px;color:#323130;margin-bottom:8px;margin-top:4px;';
    elem.appendChild(heading);

    const rowsContainer = document.createElement('div');
    rowsContainer.style.cssText = 'display:flex;flex-direction:column;gap:8px;';
    elem.appendChild(rowsContainer);

    const emptyMsg = document.createElement('div');
    emptyMsg.textContent = strings.PropertyPane_CustomAttributes_Empty;
    emptyMsg.style.cssText = 'font-size:12px;color:#605e5c;font-style:italic;margin-bottom:8px;display:none;';
    elem.appendChild(emptyMsg);

    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.textContent = strings.PropertyPane_CustomAttributes_AddButton;
    addBtn.style.cssText = 'padding:6px 14px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:13px;color:#323130;';

    const addStandardBtn = document.createElement('button');
    addStandardBtn.type = 'button';
    addStandardBtn.textContent = strings.PropertyPane_CustomAttributes_AddStandardButton;
    addStandardBtn.title = strings.PropertyPane_CustomAttributes_AddStandardTitle;
    addStandardBtn.style.cssText = 'padding:6px 14px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:13px;color:#323130;';

    // The two add buttons share a row that wraps (the pane is narrow); restoring the order is a
    // secondary action, so it is a text link on its own line underneath
    const actionsRow = document.createElement('div');
    actionsRow.style.cssText = 'display:flex;flex-wrap:wrap;gap:8px;';
    actionsRow.appendChild(addBtn);
    actionsRow.appendChild(addStandardBtn);
    elem.appendChild(actionsRow);

    const restoreOrderBtn = document.createElement('button');
    restoreOrderBtn.type = 'button';
    restoreOrderBtn.textContent = strings.PropertyPane_CustomAttributes_RestoreOrderButton;
    restoreOrderBtn.title = strings.PropertyPane_CustomAttributes_RestoreOrderTitle;
    // A real button (keyboard and screen readers) that looks like a link
    restoreOrderBtn.style.cssText = 'display:block;margin:8px 0 0;padding:0;border:0;background:none;font-size:13px;color:#0078d4;text-decoration:underline;cursor:pointer;text-align:start;';
    elem.appendChild(restoreOrderBtn);

    // The fields the Directory card shows by default, in its order
    const STANDARD_FIELDS: Array<{ field: string }> = [
      { field: 'department' }, { field: 'officeLocation' }, { field: 'mail' },
      { field: 'businessPhone' }, { field: 'mobilePhone' },
    ];

    // The Directory card's original order: the standard fields first, in their usual order, then
    // everything else (custom attributes, manager, ...) in the order it already has
    const inStandardOrder = (list: ICustomAttributeConfig[]): ICustomAttributeConfig[] => {
      const standard: ICustomAttributeConfig[] = [];
      STANDARD_FIELDS.forEach(s => list.filter(c => c.graphField === s.field).forEach(c => standard.push(c)));
      return standard.concat(list.filter(c => standard.indexOf(c) < 0));
    };

    const rowRefs: Map<string, IRowRefs> = new Map();
    const getList = (): ICustomAttributeConfig[] => (this.properties.customAttributes || []).slice();
    const findIndex = (list: ICustomAttributeConfig[], id: string): number => list.findIndex(c => c.id === id);

    const updateEmptyState = (): void => {
      emptyMsg.style.display = rowsContainer.children.length === 0 ? 'block' : 'none';
    };
    const updateAddButtonState = (): void => {
      const atCap = getList().length >= MAX_CUSTOM_ATTRIBUTES;
      addBtn.disabled = atCap;
      addBtn.style.opacity = atCap ? '0.5' : '1';
      addBtn.style.cursor = atCap ? 'default' : 'pointer';
      addBtn.title = atCap ? formatString(strings.PropertyPane_CustomAttributes_MaxTooltip, { max: MAX_CUSTOM_ATTRIBUTES }) : '';
      updateStandardBtnState();
    };
    // Disabled once every standard field is in the list (or the list is full)
    const updateStandardBtnState = (): void => {
      const list = getList();
      const present = list.map(c => c.graphField);
      const nothingToAdd = STANDARD_FIELDS.every(s => present.indexOf(s.field) >= 0) || list.length >= MAX_CUSTOM_ATTRIBUTES;
      addStandardBtn.disabled = nothingToAdd;
      addStandardBtn.style.opacity = nothingToAdd ? '0.5' : '1';
      addStandardBtn.style.cursor = nothingToAdd ? 'default' : 'pointer';
      // Restoring has nothing to do when the list is already in that order
      const alreadyInOrder = inStandardOrder(list).every((c, i) => c === list[i]);
      restoreOrderBtn.disabled = alreadyInOrder;
      restoreOrderBtn.style.opacity = alreadyInOrder ? '0.5' : '1';
      restoreOrderBtn.style.cursor = alreadyInOrder ? 'default' : 'pointer';
      restoreOrderBtn.style.textDecoration = alreadyInOrder ? 'none' : 'underline';
    };

    // The tree shows at most MAX_CHART_CARD_FIELDS extra lines: once that many are on, the
    // other rows' box is disabled (with a reason) instead of being silently ignored
    const applyCardsLimit = (list: ICustomAttributeConfig[]): void => {
      const used = list.filter(c => c.showOnChartCards).length;
      rowRefs.forEach((r, id) => {
        const on = !!list.find(c => c.id === id)?.showOnChartCards;
        const blocked = used >= MAX_CHART_CARD_FIELDS && !on;
        r.cardsCheckbox.disabled = blocked;
        r.cardsCheckbox.title = blocked ? formatString(strings.PropertyPane_CustomAttributes_TreeLimitReached, { max: MAX_CHART_CARD_FIELDS }) : '';
      });
    };

    const applyRowValues = (refs: IRowRefs, cfg: ICustomAttributeConfig, skipFocused?: boolean): void => {
      const active = document.activeElement;
      if (!(skipFocused && active === refs.fieldInput)) {
        // A value that isn't in the picker (saved by an older version) is kept
        // visible as its own option, flagged invalid below, so it isn't silently lost
        if (cfg.graphField && Array.prototype.every.call(refs.fieldInput.options, (o: HTMLOptionElement) => o.value !== cfg.graphField)) {
          const legacy = document.createElement('option');
          legacy.value = cfg.graphField;
          legacy.textContent = cfg.graphField;
          refs.fieldInput.appendChild(legacy);
        }
        refs.fieldInput.value = cfg.graphField;
        if (cfg.graphField && !isValidCustomAttributeField(cfg.graphField)) {
          refs.fieldInput.setAttribute('aria-invalid', 'true');
          refs.fieldInput.style.borderColor = '#a4262c';
          refs.fieldError.textContent = strings.PropertyPane_CustomAttributes_FieldError;
          refs.fieldError.style.display = 'block';
        } else {
          refs.fieldInput.removeAttribute('aria-invalid');
          refs.fieldInput.style.borderColor = '#c8c6c4';
          refs.fieldError.textContent = '';
          refs.fieldError.style.display = 'none';
        }
      }
      if (!(skipFocused && active === refs.labelInput)) {
        refs.labelInput.value = cfg.label;
      }
      refs.dirCheckbox.checked = cfg.showInDirectory;
      refs.chartCheckbox.checked = cfg.showInOrgChart;
      refs.filterCheckbox.checked = !!cfg.filterable;
      refs.cardsCheckbox.checked = !!cfg.showOnChartCards;
      refs.updateSummary(cfg);
      applyCardsLimit(getList());
    };

    const handle: ICustomFieldHandle = {
      changeCallback,
      sync: () => {
        const list = getList();
        rowRefs.forEach((refs, id) => {
          const cfg = list[findIndex(list, id)];
          if (cfg) applyRowValues(refs, cfg, true);
        });
        reorderRows(list);
        updateAddButtonState();
        updateEmptyState();
      },
      dispose: () => { /* no timers/rAF to clean up */ },
    };

    // Puts the row elements in the list's order and refreshes their position-dependent state
    const reorderRows = (list: ICustomAttributeConfig[]): void => {
      list.forEach((c, i) => {
        const refs = rowRefs.get(c.id);
        if (!refs) return;
        rowsContainer.appendChild(refs.row);
        refs.setPosition(i, list.length);
      });
    };

    const commit = (list: ICustomAttributeConfig[]): void => {
      if (handle.changeCallback) handle.changeCallback('customAttributes', list);
      list.forEach(c => rowRefs.get(c.id)?.updateSummary(c));
      applyCardsLimit(list);
      updateAddButtonState();
    };

    const buildRow = (cfg: ICustomAttributeConfig, ordinal: number, collapsed = false): IRowRefs => {
      const row = document.createElement('div');
      row.style.cssText = 'border:1px solid #edebe9;border-radius:4px;padding:8px;display:flex;flex-direction:column;gap:6px;';

      const line1 = document.createElement('div');
      line1.style.cssText = 'display:flex;align-items:flex-start;gap:6px;';

      const fieldWrap = document.createElement('div');
      fieldWrap.style.cssText = 'flex:1;min-width:0;';
      const fieldInputId = this._fieldId(`customattr-field-${cfg.id}`);
      const fieldLabel = document.createElement('label');
      fieldLabel.htmlFor = fieldInputId;
      fieldLabel.textContent = strings.PropertyPane_CustomAttributes_FieldNameLabel;
      fieldLabel.style.cssText = 'display:block;font-size:11px;color:#605e5c;margin-bottom:2px;';
      const fieldInput = buildFieldSelect();
      fieldInput.id = fieldInputId;
      fieldInput.setAttribute('aria-label', strings.PropertyPane_CustomAttributes_FieldNameLabel);
      fieldInput.style.cssText = 'width:100%;box-sizing:border-box;padding:4px 6px;border:1px solid #c8c6c4;border-radius:2px;font-size:13px;';
      fieldWrap.appendChild(fieldLabel);
      fieldWrap.appendChild(fieldInput);
      const fieldError = document.createElement('div');
      fieldError.setAttribute('role', 'alert');
      fieldError.style.cssText = 'font-size:11px;color:#a4262c;margin-top:2px;display:none;';
      fieldWrap.appendChild(fieldError);

      const labelWrap = document.createElement('div');
      labelWrap.style.cssText = 'flex:1;min-width:0;';
      const labelInputId = this._fieldId(`customattr-label-${cfg.id}`);
      const labelLabel = document.createElement('label');
      labelLabel.htmlFor = labelInputId;
      labelLabel.textContent = strings.PropertyPane_CustomAttributes_DisplayLabelLabel;
      labelLabel.style.cssText = 'display:block;font-size:11px;color:#605e5c;margin-bottom:2px;';
      const labelInput = document.createElement('input');
      labelInput.type = 'text';
      labelInput.id = labelInputId;
      labelInput.placeholder = strings.PropertyPane_CustomAttributes_LabelPlaceholder;
      labelInput.setAttribute('aria-label', strings.PropertyPane_CustomAttributes_DisplayLabelLabel);
      labelInput.style.cssText = 'width:100%;box-sizing:border-box;padding:4px 6px;border:1px solid #c8c6c4;border-radius:2px;font-size:13px;';
      labelWrap.appendChild(labelLabel);
      labelWrap.appendChild(labelInput);

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.textContent = '×';
      removeBtn.title = strings.PropertyPane_CustomAttributes_RemoveTitle;
      removeBtn.setAttribute('aria-label', formatString(strings.PropertyPane_CustomAttributes_RemoveAriaLabel, { ordinal: ordinal + 1 }));
      removeBtn.style.cssText = 'flex-shrink:0;width:26px;height:26px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:14px;line-height:1;color:#605e5c;margin-top:16px;';

      const makeMoveBtn = (glyph: string): HTMLButtonElement => {
        const b = document.createElement('button');
        b.type = 'button';
        b.textContent = glyph;
        b.style.cssText = 'flex-shrink:0;width:26px;height:26px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:11px;line-height:1;color:#605e5c;margin-top:16px;';
        return b;
      };
      const upBtn = makeMoveBtn('▲');
      const downBtn = makeMoveBtn('▼');
      upBtn.title = strings.PropertyPane_CustomAttributes_MoveUpTitle;
      downBtn.title = strings.PropertyPane_CustomAttributes_MoveDownTitle;

      line1.appendChild(fieldWrap);
      line1.appendChild(labelWrap);
      line1.appendChild(upBtn);
      line1.appendChild(downBtn);
      line1.appendChild(removeBtn);

      const line2 = document.createElement('div');
      line2.style.cssText = 'display:flex;align-items:center;flex-wrap:wrap;gap:6px 14px;';

      const makeCheckbox = (text: string, idSuffix: string): HTMLInputElement => {
        const wrap = document.createElement('label');
        wrap.style.cssText = 'display:flex;align-items:center;gap:4px;font-size:12px;color:#323130;cursor:pointer;';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.id = this._fieldId(`customattr-${idSuffix}-${cfg.id}`);
        const span = document.createElement('span');
        span.textContent = text;
        wrap.appendChild(cb);
        wrap.appendChild(span);
        line2.appendChild(wrap);
        return cb;
      };
      const dirCheckbox = makeCheckbox(strings.PropertyPane_CustomAttributes_ShowInDirectory, 'dir');
      const chartCheckbox = makeCheckbox(strings.PropertyPane_CustomAttributes_ShowInOrgChart, 'chart');
      const filterCheckbox = makeCheckbox(strings.PropertyPane_CustomAttributes_FilterBy, 'filter');
      const cardsCheckbox = makeCheckbox(strings.PropertyPane_CustomAttributes_ShowOnCards, 'cards');

      // One-line summary of where the field appears; clicking it shows or hides the options
      const summaryBtn = document.createElement('button');
      summaryBtn.type = 'button';
      summaryBtn.title = strings.PropertyPane_CustomAttributes_SummaryToggleTitle;
      summaryBtn.setAttribute('aria-expanded', 'true');
      summaryBtn.style.cssText = 'text-align:start;background:none;border:0;padding:2px 0;cursor:pointer;font-size:12px;color:#605e5c;';
      summaryBtn.addEventListener('click', () => {
        const open = line2.style.display === 'none';
        line2.style.display = open ? 'flex' : 'none';
        summaryBtn.setAttribute('aria-expanded', open ? 'true' : 'false');
        chevron.textContent = open ? '▾ ' : '▸ ';
      });
      const chevron = document.createElement('span');
      chevron.textContent = '▾ ';
      chevron.setAttribute('aria-hidden', 'true');
      const summaryText = document.createElement('span');
      summaryBtn.appendChild(chevron);
      summaryBtn.appendChild(summaryText);
      const updateSummary = (c: ICustomAttributeConfig): void => {
        const where: string[] = [];
        if (c.showInDirectory) where.push(strings.Settings_SectionDirectory);
        if (c.showInOrgChart) where.push(strings.PropertyPane_CustomAttributes_SummaryProfile);
        if (c.showOnChartCards) where.push(strings.PropertyPane_CustomAttributes_SummaryTree);
        if (c.filterable) where.push(strings.PropertyPane_CustomAttributes_SummaryFilter);
        summaryText.textContent = where.length
          ? formatString(strings.PropertyPane_CustomAttributes_SummaryShownOn, { where: where.join(' · ') })
          : strings.PropertyPane_CustomAttributes_SummaryNowhere;
      };

      row.appendChild(line1);
      row.appendChild(summaryBtn);
      row.appendChild(line2);

      const setPosition = (index: number, count: number): void => {
        const ordinal = index + 1;
        removeBtn.setAttribute('aria-label', formatString(strings.PropertyPane_CustomAttributes_RemoveAriaLabel, { ordinal }));
        upBtn.setAttribute('aria-label', formatString(strings.PropertyPane_CustomAttributes_MoveUpAriaLabel, { ordinal }));
        downBtn.setAttribute('aria-label', formatString(strings.PropertyPane_CustomAttributes_MoveDownAriaLabel, { ordinal }));
        upBtn.disabled = index === 0;
        downBtn.disabled = index === count - 1;
        upBtn.style.opacity = upBtn.disabled ? '0.4' : '1';
        downBtn.style.opacity = downBtn.disabled ? '0.4' : '1';
        upBtn.style.cursor = upBtn.disabled ? 'default' : 'pointer';
        downBtn.style.cursor = downBtn.disabled ? 'default' : 'pointer';
      };
      const refs: IRowRefs = { row, fieldInput, fieldError, labelInput, dirCheckbox, chartCheckbox, filterCheckbox, cardsCheckbox, updateSummary, setPosition };

      const commitFieldChange = (): void => {
        const value = fieldInput.value.trim();
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0) return;
        const prev = list[idx];
        if (prev.graphField === value) { applyRowValues(refs, prev); return; }
        // A label the admin hasn't customized (empty, or still the previous field's
        // default) follows the field; a hand-typed label is never overwritten
        const followLabel = !prev.label || prev.label === defaultLabelFor(prev.graphField);
        const next: ICustomAttributeConfig = {
          ...prev,
          graphField: value,
          label: followLabel && value ? defaultLabelFor(value) : prev.label,
        };
        applyRowValues(refs, next);
        list[idx] = next;
        commit(list);
      };
      fieldInput.addEventListener('change', commitFieldChange);

      const move = (delta: number): void => {
        const list = getList();
        const from = findIndex(list, cfg.id);
        const to = from + delta;
        if (from < 0 || to < 0 || to >= list.length) return;
        const moved = list[from];
        list[from] = list[to];
        list[to] = moved;
        commit(list);
        reorderRows(list);
        // The button that was pressed moved with its row; keep keyboard focus on it
        const target = delta < 0 ? upBtn : downBtn;
        if (!target.disabled) target.focus();
      };
      upBtn.addEventListener('click', () => move(-1));
      downBtn.addEventListener('click', () => move(1));

      const commitLabelChange = (): void => {
        const value = labelInput.value;
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0 || list[idx].label === value) return;
        list[idx] = { ...list[idx], label: value };
        commit(list);
      };
      labelInput.addEventListener('change', commitLabelChange);
      labelInput.addEventListener('blur', commitLabelChange);

      dirCheckbox.addEventListener('change', () => {
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0) return;
        list[idx] = { ...list[idx], showInDirectory: dirCheckbox.checked };
        commit(list);
      });
      chartCheckbox.addEventListener('change', () => {
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0) return;
        list[idx] = { ...list[idx], showInOrgChart: chartCheckbox.checked };
        commit(list);
      });
      filterCheckbox.addEventListener('change', () => {
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0) return;
        list[idx] = { ...list[idx], filterable: filterCheckbox.checked };
        commit(list);
      });
      cardsCheckbox.addEventListener('change', () => {
        const list = getList();
        const idx = findIndex(list, cfg.id);
        if (idx < 0) return;
        list[idx] = { ...list[idx], showOnChartCards: cardsCheckbox.checked };
        commit(list);
      });

      removeBtn.addEventListener('click', () => {
        const list = getList().filter(c => c.id !== cfg.id);
        rowRefs.delete(cfg.id);
        row.remove();
        commit(list);
        reorderRows(list);
        updateEmptyState();
      });

      // A long list opens compact: the summary line shows what each field does
      if (collapsed) summaryBtn.click();
      return refs;
    };

    const initialList = getList();
    initialList.forEach((cfg, idx) => {
      const refs = buildRow(cfg, idx, initialList.length > 3);
      rowRefs.set(cfg.id, refs);
      rowsContainer.appendChild(refs.row);
      applyRowValues(refs, cfg);
    });
    reorderRows(initialList);
    updateEmptyState();
    updateAddButtonState();

    addBtn.addEventListener('click', () => {
      const list = getList();
      if (list.length >= MAX_CUSTOM_ATTRIBUTES) return;
      const newCfg: ICustomAttributeConfig = {
        id: 'attr-' + Date.now() + '-' + Math.random().toString(36).slice(2),
        graphField: '',
        label: '',
        showInDirectory: true,
        showInOrgChart: true,
      };
      const newList = [...list, newCfg];
      const refs = buildRow(newCfg, newList.length - 1);
      rowRefs.set(newCfg.id, refs);
      rowsContainer.appendChild(refs.row);
      applyRowValues(refs, newCfg);
      updateEmptyState();
      commit(newList);
      reorderRows(newList);
      refs.fieldInput.focus();
    });

    restoreOrderBtn.addEventListener('click', () => {
      const list = getList();
      const next = inStandardOrder(list);
      if (next.every((c, i) => c === list[i])) return;
      commit(next);
      reorderRows(next);
      // Nothing left to restore, so the button disables itself; hand focus to the add button
      // rather than letting it fall back to the page
      if (restoreOrderBtn.disabled) addStandardBtn.disabled ? addBtn.focus() : addStandardBtn.focus();
    });

    // Adds the standard fields that aren't in the list yet, in the order the Directory card
    // has always shown them, so they can then be reordered, relabeled or hidden like any other
    addStandardBtn.addEventListener('click', () => {
      const list = getList();
      const present = list.map(c => c.graphField);
      const missing = STANDARD_FIELDS.filter(s => present.indexOf(s.field) < 0)
        .slice(0, Math.max(0, MAX_CUSTOM_ATTRIBUTES - list.length));
      if (missing.length === 0) return;
      const added: ICustomAttributeConfig[] = missing.map(s => ({
        id: 'attr-' + Date.now() + '-' + Math.random().toString(36).slice(2),
        graphField: s.field,
        label: defaultLabelFor(s.field),
        showInDirectory: true,
        // The profile card always shows the department as a header badge, so a row would be redundant
        showInOrgChart: s.field !== 'department',
      }));
      // The standard fields go above the custom ones, in the Directory card's usual order
      const newList = inStandardOrder([...list, ...added]);
      added.forEach((cfg, i) => {
        const refs = buildRow(cfg, list.length + i, true);
        rowRefs.set(cfg.id, refs);
        rowsContainer.appendChild(refs.row);
        applyRowValues(refs, cfg);
      });
      updateEmptyState();
      commit(newList);
      reorderRows(newList);
      updateStandardBtnState();
    });

    this._customFields.set(elem, handle);
  }

  // "Order the profile card separately": a checkbox plus a small reorder list of the fields the
  // profile card draws from the field list. The order is stored as ids in profileFieldOrder;
  // off (the default) means the card follows the main list's order.
  private _renderProfileOrderField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    const toggleWrap = document.createElement('label');
    toggleWrap.style.cssText = 'display:flex;align-items:center;gap:6px;font-size:13px;color:#323130;cursor:pointer;margin:12px 0 4px;';
    const toggle = document.createElement('input');
    toggle.type = 'checkbox';
    toggle.id = this._fieldId('profile-order-toggle');
    const toggleText = document.createElement('span');
    toggleText.textContent = strings.PropertyPane_ProfileOrder_Toggle;
    toggleWrap.appendChild(toggle);
    toggleWrap.appendChild(toggleText);

    const hint = document.createElement('div');
    hint.style.cssText = 'font-size:12px;color:#605e5c;margin-bottom:6px;';
    hint.textContent = strings.PropertyPane_ProfileOrder_Hint;

    const listEl = document.createElement('div');
    listEl.style.cssText = 'display:flex;flex-direction:column;gap:4px;';
    elem.appendChild(toggleWrap);
    elem.appendChild(hint);
    elem.appendChild(listEl);

    // The fields the profile card draws from the list (department and the headcount are fixed there)
    const eligible = () => enabledCardFields(this.properties.customAttributes, 'orgChart')
      .filter(c => PROFILE_CARD_BUILTIN_FIELDS.indexOf(c.graphField) < 0);
    const isOn = (): boolean => Array.isArray(this.properties.profileFieldOrder) && this.properties.profileFieldOrder.length > 0;
    const commit = (order: string[]): void => {
      const callback = this._customFields.get(elem)?.changeCallback;
      if (callback) callback('profileFieldOrder', order);
    };

    const build = (focus?: { id: string; dir: -1 | 1 }): void => {
      const fields = eligible();
      toggle.checked = isOn();
      // Nothing to order until at least one field is shown on the profile card
      toggle.disabled = fields.length === 0;
      listEl.innerHTML = '';
      if (!toggle.checked) return;
      const ordered = applyFieldOrder(fields, this.properties.profileFieldOrder);
      ordered.forEach((c, i) => {
        const row = document.createElement('div');
        row.style.cssText = 'display:flex;align-items:center;gap:6px;border:1px solid #edebe9;border-radius:4px;padding:4px 8px;';
        const name = document.createElement('span');
        name.textContent = c.label;
        name.style.cssText = 'flex:1;min-width:0;font-size:13px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;';
        const makeBtn = (glyph: string, title: string, ariaLabel: string, disabled: boolean, delta: -1 | 1): HTMLButtonElement => {
          const b = document.createElement('button');
          b.type = 'button';
          b.textContent = glyph;
          b.title = title;
          b.setAttribute('aria-label', ariaLabel);
          b.disabled = disabled;
          b.style.cssText = `flex-shrink:0;width:26px;height:26px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;font-size:11px;line-height:1;color:#605e5c;opacity:${disabled ? 0.4 : 1};cursor:${disabled ? 'default' : 'pointer'};`;
          b.addEventListener('click', () => {
            const ids = ordered.map(o => o.id);
            const to = i + delta;
            ids[i] = ids[to];
            ids[to] = c.id;
            commit(ids);
            build({ id: c.id, dir: delta });
          });
          return b;
        };
        const up = makeBtn('▲', strings.PropertyPane_CustomAttributes_MoveUpTitle,
          formatString(strings.PropertyPane_CustomAttributes_MoveUpAriaLabel, { ordinal: i + 1 }), i === 0, -1);
        const down = makeBtn('▼', strings.PropertyPane_CustomAttributes_MoveDownTitle,
          formatString(strings.PropertyPane_CustomAttributes_MoveDownAriaLabel, { ordinal: i + 1 }), i === ordered.length - 1, 1);
        row.appendChild(name);
        row.appendChild(up);
        row.appendChild(down);
        listEl.appendChild(row);
        // The pressed button moved with its row; keep keyboard focus on it
        if (focus && focus.id === c.id) {
          const target = focus.dir < 0 ? up : down;
          if (!target.disabled) target.focus();
          else (focus.dir < 0 ? down : up).focus();
        }
      });
    };

    toggle.addEventListener('change', () => {
      // On: start from the current (main list) order so nothing moves; off: back to following it
      commit(toggle.checked ? applyFieldOrder(eligible(), undefined).map(c => c.id) : []);
      build();
    });

    this._customFields.set(elem, { changeCallback, sync: () => build(), dispose: () => { /* no timers to clean up */ } });
    build();
  }

  private _renderExternalCsvField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    const label = document.createElement('label');
    label.textContent = strings.PropertyPane_ExternalPeople_CsvLabel;
    label.style.cssText = 'display:block;font-weight:600;font-size:14px;color:#323130;margin:4px 0 6px;';
    const input = document.createElement('input');
    input.type = 'text';
    input.id = this._fieldId('external-csv');
    input.spellcheck = false;
    input.placeholder = strings.PropertyPane_ExternalPeople_CsvPlaceholder;
    input.style.cssText = 'display:block;width:100%;box-sizing:border-box;padding:6px;border:1px solid #c8c6c4;border-radius:2px;font-size:13px;';
    label.htmlFor = input.id;
    const help = document.createElement('div');
    help.textContent = strings.PropertyPane_ExternalPeople_CsvHelp;
    help.style.cssText = 'font-size:12px;color:#605e5c;margin:6px 0;';
    const status = document.createElement('div');
    status.setAttribute('role', 'status');
    status.style.cssText = 'font-size:12px;margin:0 0 12px;display:none;';
    elem.appendChild(label); elem.appendChild(input); elem.appendChild(help); elem.appendChild(status);

    const currentUrl = (): string => (this.properties.externalPeopleCsvUrl || '').trim();

    const showStatus = (): void => {
      const report = this._externalReport;
      const lines: Array<{ text: string; error: boolean }> = [];
      if (currentUrl() && report) {
        if (report.csvError) {
          lines.push({ text: strings.PropertyPane_ExternalPeople_CsvError + (report.csvDetail ? ` (${report.csvDetail})` : ''), error: true });
        } else {
          lines.push({ text: formatString(strings.PropertyPane_ExternalPeople_CsvCount, { count: report.csvCount }), error: false });
          if (report.missingColumns.length > 0) {
            lines.push({ text: formatString(strings.PropertyPane_ExternalPeople_CsvMissingColumns, { columns: report.missingColumns.join(', ') }), error: true });
          }
        }
        const unplaced = report.unresolved.filter(u => u.id.indexOf(CSV_PERSON_ID_PREFIX) === 0).map(u => u.name);
        if (unplaced.length > 0) {
          lines.push({ text: formatString(strings.PropertyPane_ExternalPeople_UnresolvedCsv, { names: unplaced.join(', ') }), error: true });
        }
      }
      status.innerHTML = '';
      lines.forEach(l => {
        const d = document.createElement('div');
        d.textContent = l.text;
        d.style.color = l.error ? '#a4262c' : '#605e5c';
        status.appendChild(d);
      });
      status.style.display = lines.length > 0 ? 'block' : 'none';
    };

    let typingTimer = 0;
    const handle: ICustomFieldHandle = {
      changeCallback,
      sync: () => {
        if (document.activeElement !== input) input.value = this.properties.externalPeopleCsvUrl || '';
        showStatus();
      },
      dispose: () => { window.clearTimeout(typingTimer); },
    };

    const commit = (): void => {
      window.clearTimeout(typingTimer);
      const value = input.value.trim();
      if (value === currentUrl()) return;
      if (handle.changeCallback) handle.changeCallback('externalPeopleCsvUrl', value);
    };
    // A pasted link applies after a short pause — no need to press Enter or click elsewhere
    input.addEventListener('input', () => {
      window.clearTimeout(typingTimer);
      typingTimer = window.setTimeout(commit, CSV_TYPING_PAUSE_MS);
    });
    input.addEventListener('change', commit);
    input.addEventListener('blur', commit);

    input.value = this.properties.externalPeopleCsvUrl || '';
    showStatus();
    this._customFields.set(elem, handle);
  }

  private _renderExternalPeopleField(elem: HTMLElement, changeCallback: ChangeCallback): void {
    if (this._resyncCustomField(elem, changeCallback)) return;
    elem.innerHTML = '';

    type TextKey = 'name' | 'jobTitle' | 'email' | 'managerEmail';
    const TEXT_KEYS: TextKey[] = ['name', 'jobTitle', 'email', 'managerEmail'];
    interface IRowRefs {
      row: HTMLElement;
      body: HTMLElement;
      toggle: HTMLButtonElement;
      chevron: HTMLSpanElement;
      nameText: HTMLSpanElement;
      flag: HTMLSpanElement;
      inputs: { [K in TextKey]: HTMLInputElement };
      errors: { [K in 'email' | 'managerEmail']: HTMLDivElement };
      warning: HTMLDivElement;
    }

    const heading = document.createElement('div');
    heading.textContent = strings.PropertyPane_ExternalPeople_Heading;
    heading.style.cssText = 'display:block;font-weight:600;font-size:14px;color:#323130;margin-bottom:4px;margin-top:4px;';
    elem.appendChild(heading);

    const countLine = document.createElement('div');
    countLine.style.cssText = 'font-size:12px;color:#605e5c;margin-bottom:8px;display:none;';
    elem.appendChild(countLine);

    const rowsContainer = document.createElement('div');
    rowsContainer.style.cssText = 'display:flex;flex-direction:column;gap:6px;margin-bottom:8px;';
    elem.appendChild(rowsContainer);

    const emptyMsg = document.createElement('div');
    emptyMsg.textContent = strings.PropertyPane_ExternalPeople_Empty;
    emptyMsg.style.cssText = 'font-size:12px;color:#605e5c;font-style:italic;margin-bottom:8px;display:none;';
    elem.appendChild(emptyMsg);

    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.textContent = strings.PropertyPane_ExternalPeople_AddButton;
    addBtn.style.cssText = 'padding:6px 14px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:13px;color:#323130;';
    elem.appendChild(addBtn);

    const rowRefs: Map<string, IRowRefs> = new Map();
    const getList = (): IExternalPersonConfig[] => (this.properties.externalPeople || []).slice();
    const findIndex = (list: IExternalPersonConfig[], id: string): number => list.findIndex(c => c.id === id);
    const looksLikeEmail = (v: string): boolean => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v);
    const isShown = (el: HTMLElement): boolean => el.style.display !== 'none' && el.textContent !== '';

    const updateEmptyState = (): void => {
      const count = rowsContainer.children.length;
      emptyMsg.style.display = count === 0 ? 'block' : 'none';
      countLine.style.display = count === 0 ? 'none' : 'block';
      countLine.textContent = formatString(strings.PropertyPane_ExternalPeople_PeopleCount, { count });
    };

    // Collapsed rows show only the name, so a ⚠ in the header says "open me — something needs attention"
    const updateFlag = (refs: IRowRefs): void => {
      const problem = [refs.errors.email, refs.errors.managerEmail, refs.warning].filter(isShown)[0];
      refs.flag.style.display = problem ? 'inline' : 'none';
      refs.flag.title = problem ? problem.textContent || '' : '';
    };

    const setExpanded = (refs: IRowRefs, expanded: boolean): void => {
      refs.body.style.display = expanded ? 'flex' : 'none';
      refs.toggle.setAttribute('aria-expanded', expanded ? 'true' : 'false');
      refs.chevron.textContent = expanded ? '▾' : '▸';
    };

    const setName = (refs: IRowRefs, name: string): void => {
      const text = name.trim() || strings.PropertyPane_ExternalPeople_Unnamed;
      refs.nameText.textContent = text;
      refs.toggle.setAttribute('aria-label', formatString(strings.PropertyPane_ExternalPeople_ToggleRow, { name: text }));
    };

    // Email fields are optional but must look like an email when filled in
    const showValidity = (refs: IRowRefs, key: 'email' | 'managerEmail', value: string): void => {
      const invalid = !!value && !looksLikeEmail(value);
      const input = refs.inputs[key];
      const error = refs.errors[key];
      if (invalid) {
        input.setAttribute('aria-invalid', 'true');
        input.style.borderColor = '#a4262c';
        error.textContent = strings.PropertyPane_ExternalPeople_ManagerError;
        error.style.display = 'block';
      } else {
        input.removeAttribute('aria-invalid');
        input.style.borderColor = '#c8c6c4';
        error.textContent = '';
        error.style.display = 'none';
      }
      updateFlag(refs);
    };

    // The chart found no one with this row's manager email
    const showWarning = (refs: IRowRefs, id: string): void => {
      const unresolved = !!this._externalReport && this._externalReport.unresolved.some(u => u.id === id);
      refs.warning.textContent = unresolved ? strings.PropertyPane_ExternalPeople_ManagerNotFound : '';
      refs.warning.style.display = unresolved ? 'block' : 'none';
      updateFlag(refs);
    };

    const applyRowValues = (refs: IRowRefs, cfg: IExternalPersonConfig, skipFocused?: boolean): void => {
      const active = document.activeElement;
      TEXT_KEYS.forEach(key => {
        if (skipFocused && active === refs.inputs[key]) return;
        refs.inputs[key].value = cfg[key] || '';
        if (key === 'name') setName(refs, refs.inputs.name.value);
        if (key === 'email' || key === 'managerEmail') showValidity(refs, key, refs.inputs[key].value.trim());
      });
      showWarning(refs, cfg.id);
    };

    const handle: ICustomFieldHandle = {
      changeCallback,
      sync: () => {
        const list = getList();
        rowRefs.forEach((refs, id) => {
          const cfg = list[findIndex(list, id)];
          if (cfg) applyRowValues(refs, cfg, true);
        });
        updateEmptyState();
      },
      dispose: () => { /* no timers/rAF to clean up */ },
    };

    const commit = (list: IExternalPersonConfig[]): void => {
      if (handle.changeCallback) handle.changeCallback('externalPeople', list);
    };

    const buildRow = (cfg: IExternalPersonConfig, ordinal: number): IRowRefs => {
      const row = document.createElement('div');
      row.style.cssText = 'border:1px solid #edebe9;border-radius:4px;padding:4px 8px;display:flex;flex-direction:column;gap:6px;';

      // Header: always visible — expand/collapse toggle showing the name, ⚠ marker, remove button
      const header = document.createElement('div');
      header.style.cssText = 'display:flex;align-items:center;gap:6px;';
      const bodyId = this._fieldId(`external-body-${cfg.id}`);
      const toggle = document.createElement('button');
      toggle.type = 'button';
      toggle.setAttribute('aria-controls', bodyId);
      toggle.style.cssText = 'flex:1;min-width:0;display:flex;align-items:center;gap:6px;border:0;background:transparent;cursor:pointer;padding:4px 0;font-size:13px;color:#323130;text-align:left;';
      const chevron = document.createElement('span');
      chevron.setAttribute('aria-hidden', 'true');
      chevron.style.cssText = 'width:10px;flex-shrink:0;';
      const nameText = document.createElement('span');
      nameText.style.cssText = 'overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:600;';
      const flag = document.createElement('span');
      flag.textContent = '⚠';
      flag.style.cssText = 'display:none;color:#8a5a00;flex-shrink:0;';
      toggle.appendChild(chevron); toggle.appendChild(nameText); toggle.appendChild(flag);

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.textContent = '×';
      removeBtn.title = strings.PropertyPane_ExternalPeople_RemoveTitle;
      removeBtn.setAttribute('aria-label', formatString(strings.PropertyPane_ExternalPeople_RemoveAriaLabel, { ordinal: ordinal + 1 }));
      removeBtn.style.cssText = 'flex-shrink:0;width:26px;height:26px;border:1px solid #c8c6c4;border-radius:2px;background:#fff;cursor:pointer;font-size:14px;line-height:1;color:#605e5c;';
      header.appendChild(toggle); header.appendChild(removeBtn);
      row.appendChild(header);

      // Body: the fields, hidden while collapsed
      const body = document.createElement('div');
      body.id = bodyId;
      body.style.cssText = 'display:none;flex-direction:column;gap:6px;padding-bottom:6px;';
      row.appendChild(body);

      const makeInput = (key: TextKey, labelText: string, placeholder: string): HTMLInputElement => {
        const wrap = document.createElement('div');
        wrap.style.cssText = 'flex:1;min-width:0;';
        const input = document.createElement('input');
        input.type = key === 'email' || key === 'managerEmail' ? 'email' : 'text';
        input.id = this._fieldId(`external-${key}-${cfg.id}`);
        input.placeholder = placeholder;
        input.spellcheck = key === 'name' || key === 'jobTitle';
        input.style.cssText = 'width:100%;box-sizing:border-box;padding:4px 6px;border:1px solid #c8c6c4;border-radius:2px;font-size:13px;';
        const label = document.createElement('label');
        label.htmlFor = input.id;
        label.textContent = labelText;
        label.style.cssText = 'display:block;font-size:11px;color:#605e5c;margin-bottom:2px;';
        wrap.appendChild(label);
        wrap.appendChild(input);
        body.appendChild(wrap);
        return input;
      };

      const makeMessage = (id: string, color: string, role: string): HTMLDivElement => {
        const d = document.createElement('div');
        d.id = id;
        d.setAttribute('role', role);
        d.style.cssText = `font-size:11px;color:${color};margin-top:-4px;display:none;`;
        return d;
      };

      const nameInput = makeInput('name', strings.PropertyPane_ExternalPeople_NameLabel, strings.PropertyPane_ExternalPeople_NamePlaceholder);
      const titleInput = makeInput('jobTitle', strings.PropertyPane_ExternalPeople_TitleLabel, strings.PropertyPane_ExternalPeople_TitlePlaceholder);
      const emailInput = makeInput('email', strings.PropertyPane_ExternalPeople_EmailLabel, strings.PropertyPane_ExternalPeople_EmailPlaceholder);
      const emailError = makeMessage(this._fieldId(`external-emailError-${cfg.id}`), '#a4262c', 'alert');
      emailInput.setAttribute('aria-describedby', emailError.id);
      body.appendChild(emailError);
      const managerInput = makeInput('managerEmail', strings.PropertyPane_ExternalPeople_ManagerLabel, strings.PropertyPane_ExternalPeople_ManagerPlaceholder);
      const managerError = makeMessage(this._fieldId(`external-managerError-${cfg.id}`), '#a4262c', 'alert');
      const warning = makeMessage(this._fieldId(`external-managerWarning-${cfg.id}`), '#8a5a00', 'status');
      managerInput.setAttribute('aria-describedby', `${managerError.id} ${warning.id}`);
      body.appendChild(managerError);
      body.appendChild(warning);

      const refs: IRowRefs = {
        row, body, toggle, chevron, nameText, flag,
        inputs: { name: nameInput, jobTitle: titleInput, email: emailInput, managerEmail: managerInput },
        errors: { email: emailError, managerEmail: managerError },
        warning,
      };
      setName(refs, cfg.name || '');
      setExpanded(refs, false);

      toggle.addEventListener('click', () => setExpanded(refs, toggle.getAttribute('aria-expanded') !== 'true'));
      nameInput.addEventListener('input', () => setName(refs, nameInput.value));

      TEXT_KEYS.forEach(key => {
        const input = refs.inputs[key];
        const commitChange = (): void => {
          const value = key === 'name' || key === 'jobTitle' ? input.value : input.value.trim();
          if (key === 'email' || key === 'managerEmail') showValidity(refs, key, value);
          const list = getList();
          const idx = findIndex(list, cfg.id);
          if (idx < 0 || (list[idx][key] || '') === value) return;
          list[idx] = { ...list[idx], [key]: value };
          commit(list);
        };
        input.addEventListener('change', commitChange);
        input.addEventListener('blur', commitChange);
      });

      removeBtn.addEventListener('click', () => {
        const list = getList().filter(c => c.id !== cfg.id);
        rowRefs.delete(cfg.id);
        row.remove();
        commit(list);
        updateEmptyState();
      });

      return refs;
    };

    getList().forEach((cfg, idx) => {
      const refs = buildRow(cfg, idx);
      rowRefs.set(cfg.id, refs);
      rowsContainer.appendChild(refs.row);
      applyRowValues(refs, cfg);
      // People who are already entered stay collapsed; a row with no name yet is still being filled in
      setExpanded(refs, !(cfg.name || '').trim());
    });
    updateEmptyState();

    addBtn.addEventListener('click', () => {
      const newCfg: IExternalPersonConfig = {
        id: 'ext-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 8),
        name: '',
        jobTitle: '',
        email: '',
        managerEmail: '',
      };
      const newList = [...getList(), newCfg];
      const refs = buildRow(newCfg, newList.length - 1);
      rowRefs.set(newCfg.id, refs);
      rowsContainer.appendChild(refs.row);
      applyRowValues(refs, newCfg);
      setExpanded(refs, true);
      updateEmptyState();
      commit(newList);
      refs.inputs.name.focus();
    });

    this._customFields.set(elem, handle);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: strings.PropertyPane_HeaderDescription },
          // isCollapsed only gets a working expand/collapse chevron in accordion mode;
          // without it the collapsed groups show as bare headings that can't be opened.
          displayGroupsAsAccordion: true,
          groups: [
            {
              groupName: strings.PropertyPane_Group_General,
              groupFields: [
                PropertyPaneChoiceGroup('defaultView', {
                  label: strings.PropertyPane_DefaultView_Label,
                  options: [
                    { key: 'directory', text: strings.Header_DirectoryLabel, iconProps: { officeFabricIconFontName: 'People' } },
                    { key: 'orgchart', text: strings.Header_OrgChartLabel, iconProps: { officeFabricIconFontName: 'Org' } }
                  ]
                }),
                PropertyPaneTextField('topLevelUser', {
                  label: strings.PropertyPane_TopLevelUser_Label,
                  placeholder: strings.PropertyPane_TopLevelUser_Placeholder,
                  description: strings.PropertyPane_TopLevelUser_Description
                }),
                PropertyPaneChoiceGroup('dataSource', {
                  label: strings.PropertyPane_DataSource_Label,
                  options: [
                    { key: 'auto', text: strings.PropertyPane_DataSource_Auto, iconProps: { officeFabricIconFontName: 'AutoEnhanceOn' } },
                    { key: 'graph', text: strings.PropertyPane_DataSource_Graph, iconProps: { officeFabricIconFontName: 'AzureLogo' } },
                    { key: 'search', text: strings.PropertyPane_DataSource_Search, iconProps: { officeFabricIconFontName: 'Search' } }
                  ]
                }),
                this._noteField('dataSourceNoteNote', strings.PropertyPane_DataSource_Note)
              ]
            },
            {
              groupName: strings.PropertyPane_Group_CustomAttributes,
              groupFields: [
                this._noteField('customAttributesNote', strings.PropertyPane_CustomAttributes_Note),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'customAttributes',
                  properties: {
                    key: 'customAttributesField',
                    onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                      this._renderCustomAttributesField(elem, changeCallback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'profileFieldOrder',
                  properties: {
                    key: 'profileFieldOrderField',
                    onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                      this._renderProfileOrderField(elem, changeCallback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>)
              ]
            },
            {
              groupName: strings.PropertyPane_Group_VisualStyle,
              isCollapsed: true,
              groupFields: [
                PropertyPaneChoiceGroup('theme', {
                  label: strings.PropertyPane_ChartTheme_Label,
                  options: [
                    { key: 'modern',    text: strings.PropertyPane_Theme_Modern,    iconProps: { officeFabricIconFontName: 'Color' } },
                    { key: 'minimal',   text: strings.PropertyPane_Theme_Minimal,   iconProps: { officeFabricIconFontName: 'CollapseMenu' } },
                    { key: 'corporate', text: strings.PropertyPane_Theme_Corporate, iconProps: { officeFabricIconFontName: 'Work' } },
                    { key: 'dark',      text: strings.PropertyPane_Theme_Dark,      iconProps: { officeFabricIconFontName: 'ClearNight' } },
                    { key: 'custom',    text: strings.PropertyPane_Theme_Custom,    iconProps: { officeFabricIconFontName: 'Eyedropper' } },
                  ]
                }),
                ...( this.properties.theme === 'custom' ? [
                  ({
                    type: PropertyPaneFieldType.Custom,
                    targetProperty: 'accentColor',
                    properties: {
                      key: 'accentColorPicker',
                      onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                        this._renderAccentPicker(elem, changeCallback);
                      },
                      onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                    }
                  } as IPropertyPaneField<IPropertyPaneCustomFieldProps>)
                ] : []),
                PropertyPaneChoiceGroup('defaultLayout', {
                  label: strings.PropertyPane_DefaultLayout_Label,
                  options: [
                    { key: 'vertical',   text: strings.PropertyPane_Layout_Vertical,   iconProps: { officeFabricIconFontName: 'Org' } },
                    { key: 'drill',      text: strings.PropertyPane_Layout_Drill,      iconProps: { officeFabricIconFontName: 'Down' } },
                    { key: 'horizontal', text: strings.PropertyPane_Layout_Horizontal, iconProps: { officeFabricIconFontName: 'Forward' } },
                  ]
                }),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'defaultZoom',
                  properties: {
                    key: 'defaultZoomField',
                    onRender: (elem: HTMLElement, _ctx: any, callback: ChangeCallback) => {
                      this._renderZoomField(elem, callback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>),
                PropertyPaneDropdown('defaultFontScale', {
                  label: strings.PropertyPane_DefaultFontSize_Label,
                  options: [
                    { key: 0.75, text: strings.PropertyPane_FontSize_75 },
                    { key: 0.85, text: strings.PropertyPane_FontSize_85 },
                    { key: 1,    text: strings.PropertyPane_FontSize_100 },
                    { key: 1.15, text: strings.PropertyPane_FontSize_115 },
                    { key: 1.3,  text: strings.PropertyPane_FontSize_130 },
                    { key: 1.5,  text: strings.PropertyPane_FontSize_150 },
                    { key: 1.75, text: strings.PropertyPane_FontSize_175 },
                  ],
                  selectedKey: this.properties.defaultFontScale || 1,
                })
              ]
            },
            {
              groupName: strings.PropertyPane_Group_Branding,
              isCollapsed: true,
              groupFields: [
                PropertyPaneTextField('companyName', {
                  label: strings.PropertyPane_AppTitle_Label,
                  placeholder: strings.PropertyPane_AppTitle_Placeholder,
                  description: strings.PropertyPane_AppTitle_Description
                }),
                PropertyPaneTextField('logoUrl', {
                  label: strings.PropertyPane_LogoUrl_Label,
                  placeholder: strings.PropertyPane_LogoUrl_Placeholder,
                  description: strings.PropertyPane_LogoUrl_Description,
                  onGetErrorMessage: (value: string): string => this._validateLogoUrl(value)
                }),
                PropertyPaneTextField('directoryLabel', {
                  label: strings.PropertyPane_DirectoryLabel_Label,
                  placeholder: strings.Header_DirectoryLabel,
                  description: strings.PropertyPane_ViewLabel_Description
                }),
                PropertyPaneTextField('orgChartLabel', {
                  label: strings.PropertyPane_OrgChartLabel_Label,
                  placeholder: strings.Header_OrgChartLabel,
                  description: strings.PropertyPane_ViewLabel_Description
                }),
              ]
            },
            {
              groupName: strings.PropertyPane_Group_ExternalPeople,
              isCollapsed: true,
              groupFields: [
                this._noteField('externalPeopleNote', strings.PropertyPane_ExternalPeople_Note),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'externalPeopleCsvUrl',
                  properties: {
                    key: 'externalPeopleCsvField',
                    onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                      this._renderExternalCsvField(elem, changeCallback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'externalPeople',
                  properties: {
                    key: 'externalPeopleField',
                    onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                      this._renderExternalPeopleField(elem, changeCallback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>),
                PropertyPaneToggle('showExternalBadge', {
                  label: strings.PropertyPane_ExternalPeople_ShowBadge_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                })
              ]
            },
            {
              groupName: strings.PropertyPane_Group_UserFilters,
              isCollapsed: true,
              groupFields: [
                PropertyPaneTextField('excludedAccounts', {
                  label: strings.PropertyPane_ExcludedAccounts_Label,
                  placeholder: strings.PropertyPane_ExcludedAccounts_Placeholder,
                  description: strings.PropertyPane_ExcludedAccounts_Description,
                  multiline: true,
                  rows: 3
                }),
                PropertyPaneToggle('restrictToTenantDomain', {
                  label: strings.PropertyPane_RestrictTenant_Label,
                  onText: strings.PropertyPane_RestrictTenant_On,
                  offText: strings.PropertyPane_RestrictTenant_Off
                }),
                PropertyPaneToggle('hideGuestUsers', {
                  label: strings.PropertyPane_HideGuest_Label,
                  onText: strings.PropertyPane_HideGuest_On,
                  offText: strings.PropertyPane_HideGuest_Off
                }),
                PropertyPaneToggle('hideDisabledAccounts', {
                  label: strings.PropertyPane_HideDisabled_Label,
                  onText: strings.PropertyPane_HideDisabled_On,
                  offText: strings.PropertyPane_HideDisabled_Off
                }),
                this._noteField('hideDisabledAccountsNote', strings.PropertyPane_HideDisabled_Note),
                PropertyPaneToggle('hideNoJobTitle', {
                  label: strings.PropertyPane_HideNoJobTitle_Label,
                  onText: strings.PropertyPane_HideNoJobTitle_On,
                  offText: strings.PropertyPane_HideNoJobTitle_Off
                }),
                PropertyPaneToggle('hideNoDepartment', {
                  label: strings.PropertyPane_HideNoDept_Label,
                  onText: strings.PropertyPane_HideNoDept_On,
                  offText: strings.PropertyPane_HideNoDept_Off
                }),
                PropertyPaneToggle('onlyLicensedUsers', {
                  label: strings.PropertyPane_OnlyLicensed_Label,
                  onText: strings.PropertyPane_OnlyLicensed_On,
                  offText: strings.PropertyPane_OnlyLicensed_Off
                }),
                this._noteField('onlyLicensedUsersNote', strings.PropertyPane_OnlyLicensed_Note),
              ]
            },
            {
              groupName: strings.PropertyPane_Group_OrgChart,
              isCollapsed: true,
              groupFields: [
                PropertyPaneSlider('levelsBelow', {
                  label: strings.PropertyPane_LevelsBelow_Label,
                  min: 1,
                  max: 8,
                  value: 3,
                  showValue: true,
                  step: 1
                }),
                PropertyPaneTextField('dottedLineAttribute', {
                  label: strings.PropertyPane_DottedLine_Label,
                  placeholder: strings.PropertyPane_DottedLine_Placeholder,
                  description: strings.PropertyPane_DottedLine_Description,
                  onGetErrorMessage: (value: string): string => this._validateDottedLineAttribute(value)
                })
              ]
            },
            {
              groupName: strings.PropertyPane_Group_OrgChartFeatures,
              isCollapsed: true,
              groupFields: [
                this._noteField('enableFindMeNote', strings.PropertyPane_FeatureToggles_Note),
                PropertyPaneToggle('enableFindMe', {
                  label: strings.PropertyPane_FindMe_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('enableLayoutToggle', {
                  label: strings.PropertyPane_LayoutToggle_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('enableStats', {
                  label: strings.PropertyPane_Stats_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('enableDeptFilter', {
                  label: strings.PropertyPane_DeptFilter_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('enableUserFilter', {
                  label: strings.PropertyPane_UserFilter_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                })
              ]
            },
            {
              groupName: strings.PropertyPane_Group_Downloads,
              isCollapsed: true,
              groupFields: [
                this._noteField('allowPdfDownloadNote', strings.PropertyPane_Downloads_Note),
                PropertyPaneToggle('allowPdfDownload', {
                  label: strings.PropertyPane_Downloads_Pdf_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('allowCsvDownload', {
                  label: strings.PropertyPane_Downloads_Csv_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('allowImageDownload', {
                  label: strings.PropertyPane_Downloads_Image_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                })
              ]
            },
            {
              groupName: strings.PropertyPane_Group_Directory,
              isCollapsed: true,
              groupFields: [
                PropertyPaneToggle('enableDirectoryDeptFilter', {
                  label: strings.PropertyPane_DirectoryDeptFilter_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                PropertyPaneToggle('enableDirectoryOfficeFilter', {
                  label: strings.PropertyPane_DirectoryOfficeFilter_Label,
                  onText: strings.PropertyPane_Visible,
                  offText: strings.PropertyPane_Hidden
                }),
                ({
                  type: PropertyPaneFieldType.Custom,
                  targetProperty: 'pageSize',
                  properties: {
                    key: 'pageSizeField',
                    onRender: (elem: HTMLElement, _ctx: any, changeCallback: ChangeCallback) => {
                      this._renderPageSizeField(elem, changeCallback);
                    },
                    onDispose: (elem: HTMLElement) => { this._disposeCustomField(elem); }
                  }
                } as IPropertyPaneField<IPropertyPaneCustomFieldProps>),
                this._noteField('pageSizeNote', strings.PropertyPane_PageSize_Note)
              ]
            },
            {
              groupName: strings.PropertyPane_Group_Demo,
              isCollapsed: true,
              groupFields: [
                PropertyPaneToggle('useDemoData', {
                  label: strings.PropertyPane_UseDemoData_Label,
                  onText: strings.PropertyPane_UseDemoData_On,
                  offText: strings.PropertyPane_UseDemoData_Off,
                  checked: false
                }),
              ]
            }
          ]
        }
      ]
    };
  }
}
