import { IUserSettings } from '../ISmartOrgChartProps';
import { ICustomAttributeConfig } from '../../../../services/GraphService';

export interface ISettingsPanelProps {
  isOpen: boolean;
  settings: IUserSettings;
  locale: string;
  onDismiss: () => void;
  onSave: (settings: IUserSettings) => void;
  mockSize?: number;
  onMockSizeChange?: (size: number) => void;
  /** Admin-configured card fields, so readers can switch individual ones off */
  customAttributes?: ICustomAttributeConfig[];
  /** What Reset to defaults restores */
  defaultSettings: IUserSettings;
}
