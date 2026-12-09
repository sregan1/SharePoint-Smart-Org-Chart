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
 * Built-in fields the Org Chart profile card already shows in its own layout
 * (email, phones, office, department badge, headcount line). Configured entries
 * for these are skipped there so nothing appears twice. `manager` is skipped
 * separately, only when the card shows a "Reports to" chain.
 */
export const PROFILE_CARD_BUILTIN_FIELDS: string[] = [
  'mail', 'mobilePhone', 'businessPhone', 'officeLocation', 'department', 'directReports',
];

/** Configured fields that are valid (have a field and a label) and enabled for the given surface, in the admin's order. */
export function enabledCardFields(
  configs: ICustomAttributeConfig[] | undefined,
  surface: 'directory' | 'orgChart' | 'chartCards'
): ICustomAttributeConfig[] {
  return (configs || []).filter(c =>
    c.graphField && c.label &&
    (surface === 'directory' ? c.showInDirectory : surface === 'orgChart' ? c.showInOrgChart : c.showOnChartCards));
}

/** Most extra lines a chart card shows — more would push the layout around. */
export const MAX_CHART_CARD_FIELDS = 3;
