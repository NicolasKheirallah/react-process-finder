import { WebPartContext } from "@microsoft/sp-webpart-base";
import {
  IProcess,
  IProcessStep,
  FeedbackType,
} from "../models/IProcess";
import { AppConfig } from "../config/AppConfig";
import { ProcessRepository } from "./data/ProcessRepository";
import { ProcessHierarchyService } from "./data/ProcessHierarchyService";
import { IProcessFilterParams } from "./api/ProcessApiService";

export interface IListValidationResult {
  exists: boolean;
  error?: string;
  missingColumns?: string[];
}

export interface IPermissionInfo {
  canRead: boolean;
  canWrite: boolean;
  canManage: boolean;
}

export class ProcessService {
  private repository: ProcessRepository;
  private hierarchyService: ProcessHierarchyService;

  public processCatalogListName: string;
  public processStepsListName: string;
  public feedbackListName: string;

  constructor(
    context: WebPartContext,
    processCatalogListName: string = AppConfig.LISTS.PROCESS_CATALOG,
    processStepsListName: string = AppConfig.LISTS.PROCESS_STEPS,
    feedbackListName: string = AppConfig.LISTS.FEEDBACK
  ) {
    this.processCatalogListName = processCatalogListName;
    this.processStepsListName = processStepsListName;
    this.feedbackListName = feedbackListName;

    this.repository = new ProcessRepository(
      context, 
      processCatalogListName, 
      processStepsListName, 
      feedbackListName
    );
    this.hierarchyService = new ProcessHierarchyService();
  }

  /**
   * Search processes with server-side filtering
   */
  public async search(params: IProcessFilterParams): Promise<{ processes: IProcess[], hasMore: boolean }> {
    return this.repository.search(params);
  }

  /**
   * Get all processes with hierarchy built
   */
  public async getProcesses(forceRefresh: boolean = false): Promise<IProcess[]> {
    // 1. Get flat list of processes from repository
    const processes = await this.repository.getAll(forceRefresh);
    
    // 2. Build hierarchy
    const hierarchicalProcesses = this.hierarchyService.buildHierarchy(processes);
    
    // 3. Update cache with hierarchy structure (for safety, though repository also caches flat list)
    // We primarily rely on repository cache, but saving hierarchy can preserve structure if needed
    
    return hierarchicalProcesses;
  }

  /**
   * Cancel any pending API requests
   */
  public cancelPendingRequests(): void {
    // Delegate to repository's API service
    this.repository.getApi().cancelPendingRequests();
  }

  /**
   * Validates that the process catalog list exists and has required columns
   */
  public async validateListExists(): Promise<IListValidationResult> {
    // Delegate to repository's API service
    return this.repository.getApi().validateList([
      'Title', 'Category', 'Summary', 'Status'
    ]);
  }

  /**
   * Checks user permissions on the process catalog list
   */
  public async checkPermissions(): Promise<IPermissionInfo> {
    // Delegate to repository's API service
    return this.repository.getApi().getListPermissions();
  }

  /**
   * Helper method to build process hierarchy
   * Exposed for backward compatibility
   */
  public buildProcessHierarchy(processes: IProcess[]): IProcess[] {
    return this.hierarchyService.buildHierarchy(processes);
  }

  /**
   * Gets the GUID of the process catalog list
   */
  public async getProcessCatalogListId(): Promise<string> {
    return this.repository.getApi().getListId(this.processCatalogListName);
  }

  /**
   * Helper to fetch processes directly (bypassing hierarchy build)
   * Exposed for protected access in case subclasses need it
   */
  protected async fetchProcesses(): Promise<IProcess[]> {
    return this.repository.getAll(true);
  }

  /**
   * Get steps for a process
   */
  public async getProcessSteps(processId: number): Promise<IProcessStep[]> {
    return this.repository.getProcessSteps(processId);
  }

  /**
   * Submit feedback
   */
  public async submitFeedback(
    processId: number,
    feedbackType: FeedbackType,
    comments?: string
  ): Promise<void> {
    return this.repository.getApi().submitFeedback(processId, feedbackType, comments);
  }

  /**
   * Increment usage count
   */
  public async incrementUsageCount(processId: number): Promise<void> {
    return this.repository.getApi().incrementUsageCount(processId);
  }
  


  public clearCache(): void {
    this.repository.clearCache();
  }
}
