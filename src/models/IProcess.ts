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
  flowUrl?: string;  // Power Automate Flow HTTP trigger URL
  agentUrl?: string; // Copilot Agent or AI agent URL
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
export interface ISPUser {
  Id: number;
  Title: string;
  EMail: string;
}

export interface ISPLookup {
  Id: number;
  Title?: string;
}

export interface ISPProcessItem {
  Id: number;
  Title: string;
  Category: string;
  Summary?: string;
  Owner?: ISPUser; // Expand
  Author?: ISPUser; // Expand
  BackupOwner?: ISPUser; // Expand
  Keywords?: string;
  Synonyms?: string;
  PrimaryActionType?: string;
  PrimaryActionUrl?: { Url: string };
  SecondaryActions?: string; // JSON
  LastReviewedDate?: string;
  ReviewIntervalDays?: number;
  UsesPerMonth?: number;
  IsFeatured?: boolean;
  AudienceGroups?: string;
  Status?: string;
  ParentProcess?: ISPLookup; // Expand
  RelatedProcessLookups?: ISPLookup[]; // Expand
  Created?: string;
  Modified?: string;
  ChangeLog?: string;
  FlowUrl?: string;
  AgentUrl?: string;
}

export interface ISPProcessStepItem {
  Id: number;
  StepNumber: number;
  StepTitle: string;
  StepHint?: string;
  ProcessId?: number; // Plain number column
  Process?: { Id: number }; // Lookup column
}

export interface ISPEffectiveBasePermissions {
  High: number;
  Low: number;
  EffectiveBasePermissions?: ISPEffectiveBasePermissions; // For nested structure
}
