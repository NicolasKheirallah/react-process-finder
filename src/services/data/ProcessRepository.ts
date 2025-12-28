/**
 * Process Repository
 * Data access layer that coordinates API calls and caching
 */
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { ProcessApiService, IProcessFilterParams } from "../api/ProcessApiService";
import { ProcessCacheService } from "./ProcessCacheService";
import * as strings from 'ProcessFinderWebPartStrings';
import { 
  IProcess, 
  IProcessStep,
  ProcessCategory, 
  ProcessStatus, 
  ActionType, 
  IProcessOwner, 
  IProcessAction, 
  ISPProcessItem, 
  ISPUser, 
  ISPLookup 
} from "../../models/IProcess";


export class ProcessRepository {
  private api: ProcessApiService;
  private cache: ProcessCacheService;

  constructor(
    context: WebPartContext,
    processCatalogListName?: string,
    processStepsListName?: string,
    feedbackListName?: string
  ) {
    this.api = new ProcessApiService(context, processCatalogListName, processStepsListName, feedbackListName);
    this.cache = new ProcessCacheService();
  }

  /**
   * Get public access to the API service
   */
  public getApi(): ProcessApiService {
    return this.api;
  }

  /**
   * Search processes (Bypasses cache for simplicity in V1)
   */
  public async search(params: IProcessFilterParams): Promise<{ processes: IProcess[], hasMore: boolean }> {
    const { items, hasMore } = await this.api.searchProcesses(params);
    const processes = items.map(item => this.mapToProcess(item));
    return { processes, hasMore };
  }

  /**
   * Get all processes, using cache if available
   */
  public async getAll(forceRefresh: boolean = false): Promise<IProcess[]> {
    // Return cached data if available and not forced to refresh
    if (!forceRefresh) {
      const cachedData = this.cache.get();
      if (cachedData) {
        return cachedData;
      }
    }

    // Fetch fresh data
    const rawData = await this.api.fetchProcesses();
    
    // Map to domain models
    const processes = rawData.map(item => this.mapToProcess(item));
    
    // Save to cache (note: this saves flat list, hierarchy is built by service)
    this.cache.set(processes);
    
    return processes;
  }
  
  /**
   * Map SharePoint item to IProcess domain model
   */
  private mapToProcess(item: ISPProcessItem): IProcess {
    return {
      id: item.Id,
      title: item.Title,
      category: item.Category as ProcessCategory,
      summary: item.Summary || "",
      owner: this.mapUserField(item.Owner, item.Author),
      backupOwner: this.mapUserField(item.BackupOwner),
      keywords: this.parseMultiValueField(item.Keywords) || [],
      synonyms: this.parseMultiValueField(item.Synonyms) || [],
      primaryAction: {
        type: (item.PrimaryActionType as ActionType) || ActionType.External,
        url: item.PrimaryActionUrl?.Url || "",
        label: this.getActionLabel(item.PrimaryActionType || ""),
      },
      secondaryActions: this.parseSecondaryActions(item.SecondaryActions),
      lastReviewedDate: item.LastReviewedDate
        ? new Date(item.LastReviewedDate)
        : undefined,
      reviewIntervalDays: item.ReviewIntervalDays,
      usesPerMonth: item.UsesPerMonth,
      isFeatured: item.IsFeatured || false,
      audienceGroups: this.parseMultiValueField(item.AudienceGroups) || [],
      status: (item.Status as ProcessStatus) || ProcessStatus.Approved,
      // Lookup Only
      relatedProcessIds: this.parseRelatedProcessLookups(item.RelatedProcessLookups) || [],
      changeLog: item.ChangeLog,
      // Automation triggers
      flowUrl: item.FlowUrl,
      agentUrl: item.AgentUrl,
      // Default to now if created/modified are missing (shouldn't happen in SP)
      created: item.Created ? new Date(item.Created) : new Date(),
      modified: item.Modified ? new Date(item.Modified) : new Date(),
      // Lookup Only
      parentId: item.ParentProcess?.Id || undefined,
      steps: [], // Steps are lazy-loaded
      subProcesses: [], // Hierarchy is built separately
    };
  }

  /**
   * Helper to parse lookup array
   */
  private parseRelatedProcessLookups(value: ISPLookup[] | undefined): number[] | undefined {
    if (!value || !Array.isArray(value) || value.length === 0) return undefined;
    return value.map(v => v.Id);
  }

  /**
   * Helper to map user fields
   */
  private mapUserField(user: ISPUser | undefined, fallback?: ISPUser): IProcessOwner {
    const target = user || fallback;
    if (!target) {
      return {
        id: 0,
        title: "Unknown",
        email: "",
      };
    }
    return {
      id: target.Id,
      title: target.Title,
      email: target.EMail,
    };
  }

  /**
   * Helper to parse multi-value fields (semicolon or newline separated)
   */
  private parseMultiValueField(value: string | undefined): string[] | undefined {
    if (!value) return undefined;
    return value
      .split(/[;\n]+/)
      .map((k) => k.trim())
      .filter((k) => k.length > 0);
  }



  /**
   * Helper to parse JSON secondary actions
   */
  private parseSecondaryActions(value: string | undefined): IProcessAction[] | undefined {
    if (!value) return undefined;
    try {
      return JSON.parse(value);
    } catch {
      console.warn("Failed to parse secondary actions JSON");
      return undefined;
    }
  }

  /**
   * Get label for action types
   */
  private getActionLabel(actionType: string): string {
    switch (actionType) {
      case ActionType.External:
        return strings.ActionOpenLink;
      case ActionType.Form:
        return strings.ActionFillForm;
      case ActionType.Ticket:
        return strings.ActionCreateTicket;
      case ActionType.Page:
        return strings.ActionViewDetails;
      default:
        return strings.Open;
    }
  }

  /**
   * Get process steps
   */
  public async getProcessSteps(processId: number): Promise<IProcessStep[]> {
    const rawSteps = await this.api.fetchProcessSteps(processId);
    
    return rawSteps.map(item => ({
      id: item.Id,
      processId: item.ProcessId || processId,
      stepNumber: item.StepNumber, // Note: mapped to stepNumber in IProcessStep, not order
      stepTitle: item.StepTitle,
      stepHint: item.StepHint,
    }));
  }

  /**
   * Clears the internal cache
   */
  public clearCache(): void {
    this.api.cancelPendingRequests();
    this.cache.clear();
  }
}
