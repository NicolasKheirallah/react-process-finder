export enum ProcessCategory {
  All = 'All',
  HR = 'HR',
  IT = 'IT',
  Finance = 'Finance',
  Legal = 'Legal',
  Operations = 'Operations'
}

export enum ProcessStatus {
  Draft = 'Draft',
  Approved = 'Approved',
  PendingReview = 'Pending Review',
  Deprecated = 'Deprecated',
  NeedsUpdate = 'Needs Update'
}

export enum ActionType {
  Form = 'Form',
  Ticket = 'Ticket',
  Page = 'Page',
  External = 'External'
}

export interface IProcessOwner {
  id: number;
  title: string;
  email: string;
  name?: string;
}

export interface IProcessAction {
  type: ActionType;
  label: string;
  url: string;
  isPrimary?: boolean;
}

export interface IProcessStep {
  id: number;
  processId: number;
  stepNumber: number;
  stepTitle: string;
  stepHint?: string;
}

export interface IProcess {
  id: number;
  title: string;
  category: ProcessCategory;
  summary: string;
  owner: IProcessOwner;
  backupOwner?: IProcessOwner;
  keywords: string[];
  synonyms: string[];
  primaryAction?: IProcessAction;
  secondaryActions?: IProcessAction[];
  lastReviewedDate?: Date;
  reviewIntervalDays?: number;
  usesPerMonth?: number;
  isFeatured: boolean;
  audienceGroups?: string[];
  status: ProcessStatus;
  relatedProcessIds?: number[];
  changeLog?: string;
  created: Date;
  modified: Date;
  steps?: IProcessStep[];
  parentId?: number;
  subProcesses?: IProcess[];
}

export interface IFeedback {
  id: number;
  processId: number;
  feedbackType: FeedbackType;
  comments?: string;
  submittedBy: IProcessOwner;
  submittedDate: Date;
}

export enum FeedbackType {
  Helpful = 'Helpful',
  NotHelpful = 'Not Helpful',
  Outdated = 'Outdated',
  Other = 'Other'
}



export enum SortOption {
  MostUsed = 'MostUsed',
  RecentlyUpdated = 'RecentlyUpdated',
  Alphabetical = 'Alphabetical'
}

export interface IProcessFilters {
  category: ProcessCategory;
  showMostUsedOnly: boolean;
  searchQuery: string;
  sortBy: SortOption;
}
