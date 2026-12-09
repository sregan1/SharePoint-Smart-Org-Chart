import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ISmartOrgChartWebPartProps } from '../SmartOrgChartWebPart';
import { IExternalPeopleReport } from '../../../services/ExternalPeopleCsvService';

export type OrgChartTheme = 'modern' | 'minimal' | 'corporate' | 'dark' | 'custom';

export interface ISmartOrgChartProps extends ISmartOrgChartWebPartProps {
  context: WebPartContext;
  // Lets the property pane show how external people resolved (CSV file problems, unmatched managers)
  onExternalPeopleStatus?: (report: IExternalPeopleReport) => void;
  // Reports the top-level user picked in the org chart's setup form so it can be saved
  onTopLevelUserChosen?: (identifier: string) => void;
  // True when the SharePoint theme variant (a dark section, or a Teams dark/contrast theme) is inverted
  hostIsInverted?: boolean;
  // True when hosted as a Microsoft Teams tab or personal app
  isTeams?: boolean;
}

export interface IUserSettings {
  alphabetFilterField: 'firstName' | 'lastName';
  cardSize: 'small' | 'medium' | 'large';
  showEmail: boolean;
  showPhone: boolean;
  showDepartment: boolean;
  showOffice: boolean;
  levelsAbove: number;
  compactCards: boolean;
  fontScale: number;
  /** IDs of admin-configured card fields this reader has switched off (per browser) */
  hiddenFields?: string[];
}
