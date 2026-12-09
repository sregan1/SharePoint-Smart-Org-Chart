import { GraphService, ICustomAttributeConfig, IOrgNode } from '../../../../services/GraphService';
import { OrgChartTheme } from '../ISmartOrgChartProps';

export interface IOrgChartProps {
  graphService: GraphService | null;
  topLevelUser: string;
  levelsBelow: number;
  levelsAbove: number;
  showDepartment: boolean;
  showOffice: boolean;
  theme: OrgChartTheme;
  accentColor?: string;
  /** Admin-configured Entra ID attributes; only entries with showInOrgChart apply here */
  customAttributes: ICustomAttributeConfig[];
  /** Graph fields in the admin's full list (before any reader hid some) — decides which profile-card rows come from the list */
  listedFields?: string[];
  /** Separate order (field ids) for the profile card, set by the admin; absent means the main list's order */
  profileFieldOrder?: string[];
  currentUserEmail: string;
  /** Called when the setup form's choice loads successfully (no topLevelUser configured) */
  onTopLevelUserChosen?: (identifier: string) => void;
  compactCards: boolean;
  defaultLayout: 'drill' | 'vertical' | 'horizontal';
  enableFindMe: boolean;
  enableLayoutToggle: boolean;
  enableStats: boolean;
  enableDeptFilter: boolean;
  enableUserFilter: boolean;
  defaultZoom: number;
  /** False hides the print-based PDF export (pop-up printing is unreliable in Teams) */
  allowPdfExport?: boolean;
  allowCsvExport?: boolean;
  allowImageExport?: boolean;
  /** Web part instance ID — scopes localStorage state so instances on different pages don't clash */
  instanceId: string;
  /** SharePoint page's UI culture, for locale-aware date formatting in exports */
  locale: string;
}

export interface IOrgChartState {
  rootNode: IOrgNode | null;
  isLoading: boolean;
  error: string | null;
  photos: { [userId: string]: string | null };
  expandingNodes: Set<string>;
  searchQuery: string;
}
