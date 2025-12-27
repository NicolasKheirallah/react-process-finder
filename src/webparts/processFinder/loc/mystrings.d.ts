declare interface IProcessFinderWebPartStrings {
  // Property Pane
  PropertyPaneDescription: string;
  BasicGroupName: string;
  AdvancedGroupName: string;
  ProcessCatalogListNameFieldLabel: string;
  ProcessStepsListNameFieldLabel: string;
  FeedbackListNameFieldLabel: string;
  DefaultCategoryFieldLabel: string;
  MostUsedThresholdFieldLabel: string;
  ShowUsageMetricsFieldLabel: string;
  ShowFavoritesFieldLabel: string;
  ShowAdminButtonsFieldLabel: string;
  ReviewAgeThresholdFieldLabel: string;
  EnableFeedbackFieldLabel: string;
  EnableDeepLinkingFieldLabel: string;
  CacheDurationFieldLabel: string;
  LanguageFieldLabel: string;

  // UI Labels
  AppName: string;
  SearchPlaceholder: string;
  CategoryFilterLabel: string;
  SortByLabel: string;
  ShowMostUsedOnlyLabel: string;
  ClearFiltersLabel: string;
  RefreshLabel: string;

  // Categories
  CategoryAll: string;
  CategoryHR: string;
  CategoryIT: string;
  CategoryFinance: string;
  CategoryLegal: string;
  CategoryOperations: string;

  // Sort Options
  SortMostUsed: string;
  SortRecentlyUpdated: string;
  SortAlphabetical: string;

  // Process List
  NoProcessesFound: string;
  NoProcessesFoundMessage: string;
  SuggestedProcesses: string;
  RecentlyViewed: string;
  Favorites: string;
  ProcessesCount: string;
  UsesPerMonth: string;

  // Process Detail
  ProcessDetails: string;
  Owner: string;
  BackupOwner: string;
  LastReviewed: string;
  Category: string;
  Status: string;
  Keywords: string;
  Steps: string;
  RelatedProcesses: string;
  Actions: string;
  PrimaryAction: string;
  Unfavorite: string;
  Share: string;
  Description: string;
  ProcessOwner: string;
  Information: string;
  Created: string;
  SelectProcess: string;
  SelectProcessMessage: string;
  NoSteps: string;
  ClosePanel: string;
  LoadingSteps: string;
  NeedsReview: string;
  StaleWarning: string;
  Filters: string;
  AdvancedFilters: string;
  Select: string;
  BulkSelectionMode: string;
  View: string;
  Export: string;
  GridView: string;
  ListView: string;
  Compact: string;
  Comfortable: string;
  Cozy: string;
  ExportCSV: string;
  ExportJSON: string;
  PrintPDF: string;
  Verified: string;
  Popular: string;
  ParentProcess: string;
  SubProcesses: string;
  RelatedProcesses: string;
  VersionHistory: string;

  // Actions
  StartProcess: string;
  CreateTicket: string;
  FillForm: string;
  ViewDetails: string;
  OpenLink: string;
  AddToFavorites: string;
  RemoveFromFavorites: string;
  ReportOutdated: string;
  RequestUpdate: string;
  Close: string;

  // Feedback
  WasThisHelpful: string;
  Yes: string;
  No: string;
  FeedbackThankYou: string;
  FeedbackCommentPlaceholder: string;
  Submit: string;
  FeedbackSubmitted: string;

  // Status Messages
  Loading: string;
  LoadingProcesses: string;
  ErrorLoadingProcesses: string;
  ErrorSubmittingFeedback: string;
  TryAgain: string;

  // Empty States
  EmptyStateTitle: string;
  EmptyStateMessage: string;
  EmptyStateSearchMessage: string;
  EmptyStateSuggestions: string;

  // Accessibility
  AriaSearchLabel: string;
  AriaClearSearch: string;
  AriaProcessCard: string;
  AriaClosePanel: string;
  AriaFavoriteButton: string;
  Pin: string;
  Unpin: string;
  ShareLink: string;
  Pinned: string;
  OwnerTooltip: string;

  // Pagination
  Showing: string;
  Of: string;
  Page: string;
  PerPage: string;
  FirstPage: string;
  PreviousPage: string;
  NextPage: string;
  LastPage: string;
}

declare module 'ProcessFinderWebPartStrings' {
  const strings: IProcessFinderWebPartStrings;
  export = strings;
}
