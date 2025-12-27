export interface IProcessFinderWebPartProps {
  processCatalogListName: string;
  processStepsListName: string;
  feedbackListName: string;
  defaultCategory: string;
  mostUsedThreshold: number;
  showUsageMetrics: boolean;
  showFavorites: boolean;
  showAdminButtons: boolean;
  reviewAgeThreshold: number;
  enableFeedback: boolean;
  enableDeepLinking: boolean;
  cacheDuration: number;
  language: string;
}
