/**
 * Process Repository
 * Data access layer that coordinates API calls and caching
 */
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { ProcessApiService } from "../api/ProcessApiService";
import { ProcessCacheService } from "./ProcessCacheService";
import { 
  IProcess, 
  IProcessStep,
  ProcessCategory, 
  ProcessStatus, 
  ActionType,
  IProcessOwner,
  IProcessAction 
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
  private mapToProcess(item: any): IProcess {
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
        url: item.PrimaryActionLink?.Url || "",
        label: this.getActionLabel(item.PrimaryActionType),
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
  private parseRelatedProcessLookups(value: any[]): number[] | undefined {
    if (!value || !Array.isArray(value) || value.length === 0) return undefined;
    return value.map(v => v.Id);
  }

  /**
   * Helper to map user fields
   */
  private mapUserField(user: any, fallback?: any): IProcessOwner {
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
        return "Open Link";
      case ActionType.Form:
        return "Fill Form";
      case ActionType.Ticket:
        return "Create Ticket";
      case ActionType.Page:
        return "View Details";
      default:
        return "Open";
    }
  }

  /**
   * Get process steps
   */
  public async getProcessSteps(processId: number): Promise<IProcessStep[]> {
    const rawSteps = await this.api.fetchProcessSteps(processId);
    
    return rawSteps.map(item => ({
      id: item.Id,
      processId: parseInt(item.ProcessId || processId.toString(), 10),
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
