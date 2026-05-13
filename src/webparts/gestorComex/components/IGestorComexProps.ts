import type { SPHttpClient } from '@microsoft/sp-http';

export interface IGestorComexProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  spHttpClient: SPHttpClient;
  webAbsoluteUrl: string;
}
