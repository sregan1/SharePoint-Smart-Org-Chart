import { GraphService, ICustomAttributeConfig } from '../../../../services/GraphService';
import { IListColumnsPref, OrgChartTheme } from '../ISmartOrgChartProps';
import { IAdoptedStandardFields } from '../cardFields';

export interface IEmployeeDirectoryProps {
  graphService: GraphService;
  alphabetFilterField: 'firstName' | 'lastName';
  onAlphabetFieldChange: (field: 'firstName' | 'lastName') => void;
  cardSize: 'small' | 'medium' | 'large';
  showEmail: boolean;
  showPhone: boolean;
  showDepartment: boolean;
  showOffice: boolean;
  pageSize: number;
  /** Show the CSV/Excel download button (default true) */
  allowCsvExport?: boolean;
  /** Show the department / office dropdown filters in the toolbar (default true) */
  showDeptFilter?: boolean;
  showOfficeFilter?: boolean;
  theme: OrgChartTheme;
  accentColor?: string;
  /** Admin-configured Entra ID attributes; only entries with showInDirectory apply here */
  customAttributes: ICustomAttributeConfig[];
  /**
   * Standard fields the admin placed in the field list. These render from that list
   * (position, label, Directory checkbox) instead of their fixed slot, so showEmail /
   * showPhone / showDepartment / showOffice no longer apply to them.
   */
  adoptedFields?: IAdoptedStandardFields;
  /** The reader's own list-view column order and hidden columns (undefined = defaults) */
  listColumns?: IListColumnsPref;
  /** Called when the reader changes their list columns; undefined resets to the defaults */
  onListColumnsChange?: (pref: IListColumnsPref | undefined) => void;
  /** Web part instance ID — scopes localStorage state so instances on different pages don't clash */
  instanceId: string;
}
