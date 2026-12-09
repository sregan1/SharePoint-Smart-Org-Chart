import { IGraphUser } from '../../../services/GraphService';
import { downloadBlob } from '../../../services/PdfExportService';

/** Teams deep link that starts a call with the person. */
export function teamsCallUrl(mail: string): string {
  return `https://teams.microsoft.com/l/call/0/0?users=${encodeURIComponent(mail)}`;
}

/** Teams deep link that opens the "new meeting" form with the person invited. */
export function teamsMeetingUrl(mail: string): string {
  return `https://teams.microsoft.com/l/meeting/new?attendees=${encodeURIComponent(mail)}`;
}

/** The person's Microsoft 365 profile card page, on the current tenant. */
export function profileUrl(user: IGraphUser): string | undefined {
  const id = user.userPrincipalName || user.mail;
  if (!id) return undefined;
  return `${window.location.origin}/_layouts/15/me.aspx?p=${encodeURIComponent(id)}&v=work`;
}

// vCard values escape backslash, comma, semicolon and newlines
function vEsc(value: string): string {
  return value.replace(/\\/g, '\\\\').replace(/\r?\n/g, '\\n').replace(/,/g, '\\,').replace(/;/g, '\\;');
}

/** vCard 3.0 text for a person (CRLF line endings, as the format requires). */
export function buildVCard(user: IGraphUser): string {
  const name = (user.displayName || '').trim();
  const parts = name.split(/\s+/).filter(Boolean);
  const last = parts.length > 1 ? parts[parts.length - 1] : '';
  const first = parts.length > 1 ? parts.slice(0, -1).join(' ') : name;
  const lines = ['BEGIN:VCARD', 'VERSION:3.0', `N:${vEsc(last)};${vEsc(first)};;;`, `FN:${vEsc(name)}`];
  if (user.department) lines.push(`ORG:${vEsc(user.department)}`);
  if (user.jobTitle) lines.push(`TITLE:${vEsc(user.jobTitle)}`);
  if (user.mail) lines.push(`EMAIL;TYPE=INTERNET:${vEsc(user.mail)}`);
  if (user.mobilePhone) lines.push(`TEL;TYPE=CELL:${vEsc(user.mobilePhone)}`);
  (user.businessPhones || []).forEach(p => { if (p) lines.push(`TEL;TYPE=WORK:${vEsc(p)}`); });
  if (user.officeLocation) lines.push(`ADR;TYPE=WORK:;;${vEsc(user.officeLocation)};;;;`);
  lines.push('END:VCARD');
  return lines.join('\r\n') + '\r\n';
}

export function downloadVCard(user: IGraphUser): void {
  const safe = (user.displayName || 'contact').replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '_') || 'contact';
  downloadBlob(buildVCard(user), `${safe}.vcf`, 'text/vcard;charset=utf-8');
}
