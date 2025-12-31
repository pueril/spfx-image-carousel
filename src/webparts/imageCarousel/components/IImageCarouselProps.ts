import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';

export interface IImageCarouselProps {
  folderPath: string;
  siteUrl: string;
  intervalSeconds: number;
  height: number;
  spHttpClient: SPHttpClient;
  context: WebPartContext;

  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}
