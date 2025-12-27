/**
 * Process API Service
 * Handles raw SharePoint API calls for processes
 */
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { BaseApiService } from "./BaseApiService";
import { AppConfig } from "../../config/AppConfig";
import { FeedbackType } from "../../models/IProcess";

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
  /**
   * Get all processes from the catalog
   */
  public async fetchProcesses(): Promise<any[]> {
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
      "PrimaryActionLink",
      "SecondaryActions",
      "LastReviewedDate",
      "ReviewIntervalDays",
      "UsesPerMonth",
      "IsFeatured",
      "AudienceGroups",
      "Status",
      "ChangeLog",
      "Created",
      "Modified",
      "ParentProcess/Id",
      "RelatedProcessLookups/Id"
    ];

    const expandFields = "Author,Owner,BackupOwner,ParentProcess,RelatedProcessLookups";

    try {
      // Fetch with modern schema (Lookup columns)
      const response = await this.getListItems<any>(this.processCatalogListName, {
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
   * Get process steps for a specific process
   */
  public async fetchProcessSteps(processId: number): Promise<any[]> {
    const selectFields = ["Id", "StepNumber", "StepTitle", "StepHint", "ProcessId"];
    
    // First try filtering by ProcessId as a number/text field
    try {
      const response = await this.getListItems<any>(this.processStepsListName, {
        select: selectFields.join(","),
        filter: `ProcessId eq ${processId}`,
        orderBy: "StepNumber asc"
      });
      
      if (response.value && response.value.length > 0) {
        return response.value;
      }
    } catch (error) {
      // Ignore error and try next approach
      console.warn("Error fetching steps with numeric ProcessId filter, trying lookup field...");
    }

    // Fallback: Try filtering assuming Process is a lookup field
    try {
      const response = await this.getListItems<any>(this.processStepsListName, {
        select: selectFields.join(","),
        filter: `Process/Id eq ${processId}`,
        orderBy: "StepNumber asc"
      });
      return response.value;
    } catch (error) {
      console.error("Error fetching process steps:", error);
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
      const result = await this.get<any>(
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
}
