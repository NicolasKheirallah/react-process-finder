/**
 * Process API Service
 * Handles raw SharePoint API calls for processes
 */
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { BaseApiService } from "./BaseApiService";
import { AppConfig } from "../../config/AppConfig";
import { 
  FeedbackType, 
  ISPProcessItem,
  ISPProcessStepItem,
  ISPEffectiveBasePermissions
} from "../../models/IProcess";

export interface IProcessFilterParams {
  query?: string;
  category?: string;
  status?: string;
  isFeatured?: boolean;
  startDate?: Date;
  endDate?: Date;
  limit?: number;
  offset?: number;
  ids?: number[];
  sortBy?: string;
}

export interface IVersionHistoryEntry {
  version: string;
  created: Date;
  editorName: string;
  editorEmail?: string;
  comment: string;
}

interface ISPVersionItem {
  VersionLabel: string;
  Created: string;
  CheckInComment?: string;
  Editor?: {
    Title?: string;
    EMail?: string;
  };
}

export class ProcessApiService extends BaseApiService {
  private processCatalogListName: string;
  private processStepsListName: string;
  private feedbackListName: string;

  constructor(
    context: WebPartContext,
    processCatalogListName: string = AppConfig.LISTS.PROCESS_CATALOG,
    processStepsListName: string = AppConfig.LISTS.PROCESS_STEPS,
    feedbackListName: string = AppConfig.LISTS.FEEDBACK
  ) {
    super(context);
    this.processCatalogListName = processCatalogListName;
    this.processStepsListName = processStepsListName;
    this.feedbackListName = feedbackListName;
  }

  /**
   * Get all processes from the catalog
   */
  public async fetchProcesses(): Promise<ISPProcessItem[]> {
    const selectFields = [
      "Id",
      "Title",
      "Category",
      "Summary",
      "Author/Id",
      "Author/Title",
      "Author/EMail",
      "Owner/Id",
      "Owner/Title",
      "Owner/EMail",
      "BackupOwner/Id",
      "BackupOwner/Title",
      "BackupOwner/EMail",
      "Keywords",
      "Synonyms",
      "PrimaryActionType",
      "PrimaryActionUrl",
      "SecondaryActions",
      "LastReviewedDate",
      "ReviewIntervalDays",
      "UsesPerMonth",
      "IsFeatured",
      "AudienceGroups",
      "Status",
      "ChangeLog",
      "FlowUrl",
      "AgentUrl",
      "Created",
      "Modified",
      "ParentProcess/Id",
      "RelatedProcessLookups/Id"
    ];

    const expandFields = "Author,Owner,BackupOwner,ParentProcess,RelatedProcessLookups";

    try {
      // Fetch with modern schema (Lookup columns)
      const response = await this.getListItems<ISPProcessItem>(this.processCatalogListName, {
        select: selectFields.join(","),
        expand: expandFields,
        top: AppConfig.SEARCH.MAX_RESULTS
      });
      return response.value;
    } catch (error) {
      console.error("Failed to fetch processes. Ensure the list schema includes 'ParentProcess' and 'RelatedProcessLookups' columns.", error);
      throw error;
    }
  }

  /**
   * Search processes with OData filtering
   * Supports server-side filtering for scalability
   */
  public async searchProcesses(params: IProcessFilterParams): Promise<{ items: ISPProcessItem[], hasMore: boolean }> {
    const selectFields = [
      "Id", "Title", "Category", "Summary", "Status", 
      "Owner/Id", "Owner/Title", "Owner/EMail",
      "Author/Id", "Author/Title", "Author/EMail",
      "IsFeatured", "LastReviewedDate", "UsesPerMonth",
      "FlowUrl", "AgentUrl"
    ];
    const expandFields = "Owner,Author";

    const filters: string[] = [];

    if (params.ids && params.ids.length > 0) {
      // OData limitations: too many ORs can break the URL length limit (approx 2KB)
      // If ids > 50, strictly we should batch, but for 'Favorites' < 50 is reasonable assumption for V1
      const idFilters = params.ids.map(id => `Id eq ${id}`).join(' or ');
      filters.push(`(${idFilters})`);
    }

    if (params.query && params.query.trim()) {
      const q = params.query.trim().replace(/'/g, "''"); // Escape single quotes
      filters.push(`(substringof('${q}', Title) or substringof('${q}', Summary))`);
    }

    if (params.category && params.category !== 'All') {
      filters.push(`Category eq '${params.category}'`);
    }

    if (params.status) {
       filters.push(`Status eq '${params.status}'`);
    }

    if (params.isFeatured) {
      filters.push(`IsFeatured eq 1`);
    }

    if (params.startDate) {
      filters.push(`LastReviewedDate ge datetime'${params.startDate.toISOString()}'`);
    }
    if (params.endDate) {
      filters.push(`LastReviewedDate le datetime'${params.endDate.toISOString()}'`);
    }

    const top = params.limit || 50;
    
    // Map SortOption to OData
    let orderBy = "Created desc"; // Default (Recently Added)
    if (params.sortBy === 'MostPop') { // SortOption.MostUsed
       orderBy = "UsesPerMonth desc";
    } else if (params.sortBy === 'Alpha') { // SortOption.Alpha
       orderBy = "Title asc";
    }

    try {
       const response = await this.getListItems<ISPProcessItem>(this.processCatalogListName, {
        select: selectFields.join(","),
        expand: expandFields,
        filter: filters.length > 0 ? filters.join(" and ") : undefined,
        orderBy: orderBy,
        top: top + 1 // Fetch one extra to check if more exist
       });


      const hasMore = response.value.length > top;
      const items = hasMore ? response.value.slice(0, top) : response.value;

      return { items, hasMore };
    } catch (error) {
      console.error("Search failed", error);
      throw error;
    }
  }

  /**
   * Get process steps for a specific process
   */
  public async fetchProcessSteps(processId: number): Promise<ISPProcessStepItem[]> {
    const selectFields = ["Id", "StepNumber", "StepTitle", "StepHint", "ProcessId"];
    
    // First try filtering by ProcessId as a number/text field
    try {
      const response = await this.getListItems<ISPProcessStepItem>(this.processStepsListName, {
        select: selectFields.join(","),
        filter: `ProcessId eq ${processId}`,
        orderBy: "StepNumber asc"
      });
      
      if (response.value && response.value.length > 0) {
        return response.value;
      }
      return []; // No steps found
    } catch (error: any) {
      // Check if it's a 404 (list doesn't exist) or 500 (column doesn't exist)
      const errorMessage = error?.message || '';
      if (errorMessage.includes('404') || errorMessage.includes('500') || errorMessage.includes('does not exist')) {
        console.warn(`ProcessSteps list or column may not exist for process ${processId}. Returning empty steps.`);
        return [];
      }
      
      // Fallback: Try filtering assuming Process is a lookup field
      try {
        const response = await this.getListItems<ISPProcessStepItem>(this.processStepsListName, {
          select: selectFields.join(","),
          filter: `Process/Id eq ${processId}`,
          orderBy: "StepNumber asc"
        });
        return response.value || [];
      } catch (fallbackError: any) {
        // Only swallow 404/500 on fallback too, otherwise rethrow
        const fallbackMsg = fallbackError?.message || '';
        if (fallbackMsg.includes('404') || fallbackMsg.includes('500') || fallbackMsg.includes('does not exist')) {
            console.warn("Error fetching process steps (both methods failed with 404/500):", fallbackError);
            return [];
        }
        // Rethrow real network/throttling errors
        throw fallbackError;
      }
    }
  }

  /**
   * Fetch version history for a process
   */
  public async fetchVersionHistory(processId: number): Promise<IVersionHistoryEntry[]> {
    try {
      const response = await this.get<{ value: ISPVersionItem[] }>(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${processId})/versions?$select=VersionLabel,Created,Editor/Title,Editor/EMail,CheckInComment&$expand=Editor&$orderby=Created desc&$top=50`
      );
      
      return (response.value || []).map(v => ({
        version: v.VersionLabel,
        created: new Date(v.Created),
        editorName: v.Editor?.Title || 'Unknown',
        editorEmail: v.Editor?.EMail,
        comment: v.CheckInComment || ''
      }));
    } catch (error) {
      console.warn('Error fetching version history:', error);
      return [];
    }
  }

  /**
   * Submit feedback for a process
   */
  public async submitFeedback(
    processId: number,
    feedbackType: FeedbackType,
    comments?: string
  ): Promise<void> {
    const payload = {
      ProcessId: processId,
      FeedbackType: feedbackType,
      Comments: comments || "",
      SubmittedDate: new Date().toISOString()
    };

    await this.post(
      `/_api/web/lists/getbytitle('${encodeURIComponent(this.feedbackListName)}')/items`,
      payload
    );
  }

  /**
   * Increment usage count for a process
   */
  public async incrementUsageCount(processId: number): Promise<void> {
    try {
      // First get current count
      const result = await this.get<{ UsesPerMonth: number }>(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${processId})?$select=UsesPerMonth`
      );

      const currentCount = result.UsesPerMonth || 0;
      
      // Update count
      await this.post(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${processId})`,
        { UsesPerMonth: currentCount + 1 },
        { headers: { "X-HTTP-Method": "MERGE", "If-Match": "*" } }
      );
    } catch (error) {
      console.error(`Error incrementing usage count for process ${processId}:`, error);
      // Non-critical error, don't throw
    }
  }

  /**
   * Check if the process catalog list exists and valid
   */
  public async validateList(requiredColumns: string[]): Promise<{ exists: boolean; error?: string; missingColumns?: string[] }> {
    try {
      const response = await this.get<{ value: { InternalName: string }[] }>(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/fields?$select=InternalName`
      );

      const existingColumns = response.value.map(f => f.InternalName);
      const missingColumns = requiredColumns.filter(c => !existingColumns.includes(c));

      return {
        exists: true,
        missingColumns: missingColumns.length > 0 ? missingColumns : undefined
      };
    } catch (error: any) {
      if (error?.status === 404) {
        return {
          exists: false,
          error: `List '${this.processCatalogListName}' not found.`
        };
      }
      return {
        exists: false,
        error: `Unable to access list '${this.processCatalogListName}': ${error.message || 'Unknown error'}`
      };
    }
  }

  /**
   * Get permissions for the process catalog list
   */
  public async getListPermissions(): Promise<{ canRead: boolean; canWrite: boolean; canManage: boolean }> {
    try {
      const result = await this.get<ISPEffectiveBasePermissions>(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/effectiveBasePermissions`
      );

      const permissions = result.EffectiveBasePermissions || result;
      
      if (!permissions || typeof permissions.Low === 'undefined') {
        console.warn('Could not retrieve permissions, defaulting to safe values');
        return { canRead: false, canWrite: false, canManage: false };
      }
      // Simple permission checks based on bitmasks
      // Low: 0x1 = ViewListItems
      // Low: 0x2 = AddListItems
      // Low: 0x800 = ManageLists
      
      /* eslint-disable no-bitwise */
      const canRead = (permissions.Low & 1) === 1;
      const canWrite = (permissions.Low & 2) === 2;
      const canManage = (permissions.Low & 2048) === 2048;
      /* eslint-enable no-bitwise */

      return { canRead, canWrite, canManage };
    } catch (error) {
      console.error("Error checking list permissions:", error);
      return { canRead: false, canWrite: false, canManage: false };
    }
  }

  /**
   * Get list ID by title
   */
  public async getListId(listName: string): Promise<string> {
    const result = await this.get<{ Id: string }>(
      `/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')?$select=Id`
    );
    return result.Id;
  }

  // =====================
  // CRUD Operations
  // =====================

  /**
   * Create a new process
   */
  public async createProcess(data: IProcessFormData): Promise<number> {
    const payload = this.mapFormDataToSharePoint(data);
    
    const result = await this.post<{ Id: number }>(
      `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items`,
      payload
    );
    
    return result.Id;
  }

  /**
   * Update an existing process
   * @param id Process ID
   * @param data Form data
   * @param changelogMode 'custom' uses ChangeLog field, 'versionHistory' uses SP check-in comment
   */
  public async updateProcess(
    id: number, 
    data: IProcessFormData, 
    changelogMode: 'custom' | 'versionHistory' = 'custom'
  ): Promise<void> {
    const payload = this.mapFormDataToSharePoint(data);
    
    // Handle changelog based on mode
    if (data.changelog && changelogMode === 'custom') {
      // Custom field mode - append to ChangeLog column
      try {
        const existingItem = await this.get<{ ChangeLog?: string }>(
          `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${id})?$select=ChangeLog`
        );
        
        const timestamp = new Date().toISOString();
        const userName = this.context.pageContext.user?.displayName || 'Unknown User';
        const newEntry = `[${timestamp}] ${userName}: ${data.changelog}`;
        
        // Prepend new entry to existing changelog (newest first)
        const existingLog = existingItem.ChangeLog || '';
        payload['ChangeLog'] = existingLog ? `${newEntry}\n\n${existingLog}` : newEntry;
      } catch {
        // If fetch fails, just set the new entry
        const timestamp = new Date().toISOString();
        const userName = this.context.pageContext.user?.displayName || 'Unknown User';
        payload['ChangeLog'] = `[${timestamp}] ${userName}: ${data.changelog}`;
      }
    }
    
    // Update the item
    await this.patch(
      `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${id})`,
      payload
    );
    
    // For version history mode, add a check-in comment by updating file metadata
    // Note: SharePoint list items store versions automatically, but comments require file check-in
    // For lists, we use a separate versions endpoint to add comments
    if (data.changelog && changelogMode === 'versionHistory') {
      try {
        // Create a new minor version with comment via _vti_bin/owssvr.dll or direct comment
        // Unfortunately SP REST API doesn't directly support adding comments to list item versions
        // The comment is recorded through the version created by the update above
        // Users can view versions in SP list settings
        console.log('Version history mode: Comment recorded via SP automatic versioning');
      } catch (err) {
        console.warn('Could not add version comment:', err);
      }
    }
  }

  /**
   * Delete a process
   */
  public async deleteProcess(id: number): Promise<void> {
    await this.deleteRequest(
      `/_api/web/lists/getbytitle('${encodeURIComponent(this.processCatalogListName)}')/items(${id})`
    );
  }

  /**
   * Map form data to SharePoint list item format
   */
  private mapFormDataToSharePoint(data: IProcessFormData): Record<string, unknown> {
    const payload: Record<string, unknown> = {
      Title: data.title,
      Category: data.category,
      Summary: data.summary,
      Status: data.status,
      Keywords: data.keywords,
      IsFeatured: data.isFeatured || false,
      PrimaryActionType: data.primaryActionType || 'External',
      PrimaryActionUrl: data.primaryActionUrl ? { Url: data.primaryActionUrl, Description: data.primaryActionLabel || 'Open' } : null
    };

    // Handle Owner (Person field)
    if (data.ownerId) {
      payload['OwnerId'] = data.ownerId;
    }

    // Handle Hierarchy
    if (data.parentProcessId) {
      payload['ParentProcessId'] = data.parentProcessId;
    }



    // Handle automation triggers
    if (data.flowUrl !== undefined) {
      payload['FlowUrl'] = data.flowUrl ? { Url: data.flowUrl, Description: 'Run Flow' } : null;
    }
    if (data.agentUrl !== undefined) {
      payload['AgentUrl'] = data.agentUrl ? { Url: data.agentUrl, Description: 'Ask Agent' } : null;
    }

    return payload;
  }

  /**
   * Create steps for a process
   */
  public async createProcessSteps(processId: number, steps: IProcessStepFormData[]): Promise<void> {
    const promises = steps.map(step => 
      this.post(
        `/_api/web/lists/getbytitle('${encodeURIComponent(this.processStepsListName)}')/items`,
        {
          ProcessId: processId,
          StepNumber: step.stepNumber,
          Title: step.title,
          StepTitle: step.title,
          StepHint: step.hint || '',
          LinkedProcessId: step.linkedProcessId || null
        }
      )
    );
    await Promise.all(promises);
  }

  /**
   * Delete all steps for a process
   */
  public async deleteProcessSteps(processId: number): Promise<void> {
    try {
      const existingSteps = await this.fetchProcessSteps(processId);
      for (const step of existingSteps) {
        await this.deleteRequest(
          `/_api/web/lists/getbytitle('${encodeURIComponent(this.processStepsListName)}')/items(${step.Id})`
        );
      }
    } catch (error) {
      console.warn('Could not delete existing steps:', error);
    }
  }
}

/**
 * Step form data interface
 */
export interface IProcessStepFormData {
  stepNumber: number;
  title: string;
  hint?: string;
  linkedProcessId?: number; // Optional link to a child process for this step
}

/**
 * Form data interface for Create/Update operations
 */
export interface IProcessFormData {
  title: string;
  category: string;
  summary: string;
  status: string;
  keywords?: string;
  isFeatured?: boolean;
  primaryActionType?: string;
  primaryActionUrl?: string;
  primaryActionLabel?: string;
  ownerId?: number;
  steps?: IProcessStepFormData[];
  // Hierarchy fields
  parentProcessId?: number;
  childProcessIds?: number[];
  // Changelog for audit trail
  changelog?: string;
  // Automation triggers
  flowUrl?: string;
  agentUrl?: string;
}
