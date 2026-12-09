import { ICustomAttributeConfig, IGraphUser } from '../../../services/GraphService';

/**
 * Shared by the Directory (cards and list) and the Org Chart profile card, so a
 * configured field (see ICustomAttributeConfig) resolves, looks and links the
 * same way everywhere.
 */

/** Things that need the loaded org data, supplied by the caller. */
export interface ICardFieldContext {
  /** Display name of the person's (visible) manager */
  managerName?: string;
  /** Number of direct reports */
  directReportCount?: number;
}

/** Value of a configured field — a built-in (manager, phones, ...) or a custom Entra ID attribute. Empty string when there is none. */
export function getCardFieldValue(user: IGraphUser, field: string, ctx: ICardFieldContext): string {
  switch (field) {
    case 'manager':           return ctx.managerName || '';
    case 'mobilePhone':       return user.mobilePhone || '';
    case 'businessPhone':     return (user.businessPhones && user.businessPhones[0]) || '';
    case 'department':        return user.department || '';
    case 'officeLocation':    return user.officeLocation || '';
    case 'mail':              return user.mail || '';
    case 'userPrincipalName': return user.userPrincipalName || '';
    case 'directReports':     return ctx.directReportCount && ctx.directReportCount > 0 ? String(ctx.directReportCount) : '';
    case 'employeeHireDate':  return formatDateValue(user.customAttributes?.[field]);
    default:                  return user.customAttributes?.[field] || '';
  }
}

// Graph returns dates as ISO timestamps (2021-03-15T00:00:00Z). Show them as a
// date in the viewer's locale; anything that doesn't parse is shown as-is.
// Rendered in UTC so a midnight-UTC date doesn't slip to the previous day in
// time zones behind UTC.
function formatDateValue(raw: string | undefined): string {
  if (!raw) return '';
  const ms = Date.parse(raw);
  if (isNaN(ms)) return raw;
  return new Date(ms).toLocaleDateString(undefined, { timeZone: 'UTC' });
}

export function getCardFieldIcon(field: string): string {
  switch (field) {
    case 'manager':           return 'Contact';
    case 'mobilePhone':       return 'CellPhone';
    case 'businessPhone':     return 'Phone';
    case 'department':        return 'Work';
    case 'officeLocation':    return 'POI';
    case 'mail':              return 'Mail';
    case 'userPrincipalName': return 'Contact';
    case 'directReports':     return 'Group';
    default:                  return 'Tag';
  }
}

/** Phone and email fields render as tap-to-call / mailto links; everything else is plain text. */
export function getCardFieldHref(field: string, value: string): string | undefined {
  switch (field) {
    case 'mobilePhone':
    case 'businessPhone': return `tel:${value}`;
    case 'mail':          return `mailto:${value}`;
    default:              return undefined;
  }
}

/**
 * Built-in fields the Org Chart profile card always shows in its own layout (the
 * department badge and the headcount line); configured entries for these are skipped
 * there so nothing appears twice. Email, phones and office are different: when they are
 * in the field list the card renders them from it (position, label, Org Chart checkbox)
 * and drops its fixed row. `manager` is skipped separately, only when the card shows a
 * "Reports to" chain.
 */
export const PROFILE_CARD_BUILTIN_FIELDS: string[] = ['department', 'directReports'];

/** Configured fields that are valid (have a field and a label) and enabled for the given surface, in the admin's order. */
export function enabledCardFields(
  configs: ICustomAttributeConfig[] | undefined,
  surface: 'directory' | 'orgChart' | 'chartCards'
): ICustomAttributeConfig[] {
  return (configs || []).filter(c =>
    c.graphField && c.label &&
    (surface === 'directory' ? c.showInDirectory : surface === 'orgChart' ? c.showInOrgChart : c.showOnChartCards));
}

/**
 * Which of the always-on standard fields (the ones with a fixed spot on the
 * Directory card and table) the admin has put in the configured field list.
 * A listed standard field is rendered from the list — at its position, with its
 * label, and per its Directory checkbox — instead of from the fixed slot, so it
 * is never shown twice. The reader's show/hide toggles for it move to the list
 * entry too (see hiddenFields).
 */
export interface IAdoptedStandardFields {
  email: boolean;
  phone: boolean;
  department: boolean;
  office: boolean;
}

export function getAdoptedStandardFields(configs: ICustomAttributeConfig[] | undefined): IAdoptedStandardFields {
  const has = (...fields: string[]): boolean =>
    (configs || []).some(c => !!c.graphField && fields.indexOf(c.graphField) >= 0);
  return {
    email: has('mail'),
    phone: has('mobilePhone', 'businessPhone'),
    department: has('department'),
    office: has('officeLocation'),
  };
}

/** The Graph fields present in the configured list (valid entries only), whatever surfaces they're enabled for. */
export function getListedGraphFields(configs: ICustomAttributeConfig[] | undefined): string[] {
  return (configs || []).map(c => c.graphField).filter(f => !!f);
}

/**
 * Orders items by an optional separate id order (the profile card's own order). Ids that
 * are no longer present are ignored; items the order doesn't mention (fields added later)
 * follow in their original order. An empty or missing order leaves the items as they are.
 */
export function applyFieldOrder<T extends { id: string }>(items: T[], order: string[] | undefined): T[] {
  if (!order || order.length === 0) return items;
  const out: T[] = [];
  order.forEach(id => {
    const item = items.filter(i => i.id === id)[0];
    if (item && out.indexOf(item) < 0) out.push(item);
  });
  return out.concat(items.filter(i => out.indexOf(i) < 0));
}

/** Most extra lines a chart card shows — more would push the layout around. */
export const MAX_CHART_CARD_FIELDS = 3;
