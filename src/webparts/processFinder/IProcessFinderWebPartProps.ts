export interface IProcessFinderWebPartProps {
  // List Configuration
  processCatalogListName: string;
  processStepsListName: string;
  feedbackListName: string;
  
  // Basic Settings
  defaultCategory: string;
  mostUsedThreshold: number;
  reviewAgeThreshold: number;
  cacheDuration: number;
  language: string;

  // Feature Toggles
  showUsageMetrics: boolean;
  showFavorites: boolean;
  showAdminButtons: boolean;
  enableFeedback: boolean;
  enableDeepLinking: boolean;
  enableCommandPalette: boolean;
  enableBulkOperations: boolean;
  enableRecentlyViewed: boolean;
  enablePinnedProcesses: boolean;

  // UI Settings
  defaultPageSize: number;
  maxRecentItems: number;
  defaultViewMode: 'grid' | 'list';
  defaultViewDensity: 'compact' | 'comfortable' | 'cozy';
  gridColumns: 'auto' | '1' | '2';
  
  // Theme/Color Settings (empty = use SharePoint theme)
  primaryColor: string;
  backgroundColor: string;
  cardBackgroundColor: string;
  headerTextColor: string;
  
  // Category Colors
  categoryColorHR: string;
  categoryColorIT: string;
  categoryColorFinance: string;
  categoryColorLegal: string;
  categoryColorOperations: string;
  
  // Changelog Mode
  changelogMode: 'custom' | 'versionHistory';
  
  // Behavior Settings
  searchDebounceMs: number;
}
