import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { IProvisioningResult } from '../models/IProvisioningResult';
import demoData from '../data/demo-data.json';

export class GraphDataImportService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  private async getGraphClient(): Promise<MSGraphClientV3> {
    return await this.context.msGraphClientFactory.getClient('3');
  }

  private getSiteApiPath(hostname: string, sitePath: string): string {
    return (!sitePath || sitePath === '/')
      ? `/sites/${hostname}`
      : `/sites/${hostname}:${sitePath}:`;
  }

  private async getListId(client: MSGraphClientV3, hostname: string, sitePath: string, listName: string): Promise<string | null> {
    try {
      const siteApiPath = this.getSiteApiPath(hostname, sitePath);
      const response = await client
        .api(`${siteApiPath}/lists`)
        .version('v1.0')
        .filter(`displayName eq '${listName}'`)
        .select('id')
        .get();

      if (response.value && response.value.length > 0) {
        return response.value[0].id;
      }
      return null;
    } catch (error) {
      console.error(`Error getting list ID for ${listName}:`, error);
      return null;
    }
  }

  private async getListColumns(client: MSGraphClientV3, siteApiPath: string, listId: string): Promise<any[]> {
    try {
      const response = await client
        .api(`${siteApiPath}/lists/${listId}/columns`)
        .version('v1.0')
        .select('name,displayName')
        .get();

      return response.value || [];
    } catch (error) {
      console.error('Error getting list columns:', error);
      return [];
    }
  }

  public async importDemoData(): Promise<IProvisioningResult> {
    const results: string[] = [];
    let processIdMap: { [oldId: number]: number } = {};

    try {
      const client = await this.getGraphClient();
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      const hostname = new URL(siteUrl).hostname;
      const sitePath = this.context.pageContext.web.serverRelativeUrl;
      const graphSitePath = sitePath === '/' ? '' : sitePath;
      const siteApiPath = this.getSiteApiPath(hostname, graphSitePath);

      // Get list IDs
      const processCatalogId = await this.getListId(client, hostname, graphSitePath, 'ProcessCatalog');
      const processStepsId = await this.getListId(client, hostname, graphSitePath, 'ProcessSteps');

      if (!processCatalogId) {
        return {
          success: false,
          message: 'ProcessCatalog list not found. Please provision lists first.',
          details: results
        };
      }

      if (!processStepsId) {
        return {
          success: false,
          message: 'ProcessSteps list not found. Please provision lists first.',
          details: results
        };
      }

      results.push('Found required SharePoint lists');

      // Get available columns to ensure we only use fields that exist
      const catalogColumns = await this.getListColumns(client, siteApiPath, processCatalogId);
      const catalogColumnNames = catalogColumns.map(c => c.name);
      results.push(`Found ${catalogColumnNames.length} columns in ProcessCatalog`);

      // Import ProcessCatalog items
      results.push(`Importing ${demoData.processCatalog.length} processes...`);
      let processCount = 0;

      for (const process of demoData.processCatalog) {
        try {
          // Parse secondary actions if it's a string
          let secondaryActions = process.SecondaryActions;
          if (typeof secondaryActions === 'string') {
            try {
              // Validate it's valid JSON
              JSON.parse(secondaryActions);
            } catch {
              secondaryActions = '[]';
            }
          }

          // Build payload with only fields that exist in the list
          const fields: any = {
            Title: process.Title
          };

          // Add optional fields only if they exist
          if (catalogColumnNames.includes('Category')) fields.Category = process.Category;
          if (catalogColumnNames.includes('Summary')) fields.Summary = process.Summary;
          if (catalogColumnNames.includes('Status')) fields.Status = process.Status;
          if (catalogColumnNames.includes('Keywords')) fields.Keywords = process.Keywords;
          if (catalogColumnNames.includes('Synonyms')) fields.Synonyms = process.Synonyms;
          if (catalogColumnNames.includes('PrimaryActionType')) fields.PrimaryActionType = process.PrimaryActionType;
          if (catalogColumnNames.includes('PrimaryActionLink')) fields.PrimaryActionLink = process.PrimaryActionLink;
          if (catalogColumnNames.includes('SecondaryActions')) fields.SecondaryActions = secondaryActions;
          if (catalogColumnNames.includes('LastReviewedDate')) fields.LastReviewedDate = process.LastReviewedDate;
          if (catalogColumnNames.includes('ReviewIntervalDays')) fields.ReviewIntervalDays = process.ReviewIntervalDays;
          if (catalogColumnNames.includes('UsesPerMonth')) fields.UsesPerMonth = process.UsesPerMonth;
          if (catalogColumnNames.includes('IsFeatured')) fields.IsFeatured = process.IsFeatured;
          if (catalogColumnNames.includes('AudienceGroups')) fields.AudienceGroups = process.AudienceGroups;
          if (catalogColumnNames.includes('ChangeLog')) fields.ChangeLog = process.ChangeLog;


          // Person fields need special handling - they can't be set via Graph API easily
          // Skip Owner and BackupOwner for now as they require user ID lookups

          const itemPayload = {
            fields: fields
          };

          const response = await client
            .api(`${siteApiPath}/lists/${processCatalogId}/items`)
            .version('v1.0')
            .post(itemPayload);

          // Map the demo process ID (index) to the SharePoint item ID
          processIdMap[processCount] = parseInt(response.id);
          processCount++;

          // Add a small delay to avoid throttling
          await new Promise(resolve => setTimeout(resolve, 100));
        } catch (error) {
          results.push(`⚠ Failed to import process: ${process.Title} - ${error.message}`);
        }
      }

      results.push(`✓ Imported ${processCount} processes`);

      // Link Hierarchy (Parent/Child) & Related Processes
      results.push('Linking parent/child relationships and related processes...');
      let linkCount = 0;
      let hierarchyIndex = 0;
      
      // Create Title -> ID map for resolving related processes by name
      const titleToIdMap: { [title: string]: number } = {};
      processCount = 0;
      for (const process of demoData.processCatalog) {
          const id = processIdMap[processCount];
          if (id && process.Title) {
              titleToIdMap[process.Title.trim()] = id;
          }
          processCount++;
      }

      hierarchyIndex = 0;
      for (const process of demoData.processCatalog) {
        const childId = processIdMap[hierarchyIndex];
        const parentIdRef = (process as any).ParentId;
        const relatedRef = process.RelatedProcesses;
        
        let shouldUpdate = false;
        let updatePayload: any = { fields: {} };

        // 1. Handle Parent Link
        if (parentIdRef !== undefined && parentIdRef !== null) {
          const parentId = processIdMap[parentIdRef]; 
          
          if (childId && parentId) {
             updatePayload.fields.ParentProcessLookupId = parentId; // Set Lookup
             shouldUpdate = true;
          }
        }
        
        // 2. Handle Related Processes (Resolve Names to IDs)
        if (relatedRef && typeof relatedRef === 'string') {
            const relatedNames = relatedRef.split(/[;,]+/).map(s => s.trim()).filter(s => s);
            const relatedIds: number[] = [];
            
            for (const name of relatedNames) {
                const rId = titleToIdMap[name];
                if (rId) relatedIds.push(rId);
            }
            
            if (relatedIds.length > 0) {
                // Update Multi-Lookup
                updatePayload.fields['RelatedProcessLookups@odata.type'] = 'Collection(Edm.Int32)';
                updatePayload.fields.RelatedProcessLookups = relatedIds;
                shouldUpdate = true;
            }
        }

        if (shouldUpdate && childId) {
            try {
              await client
                .api(`${siteApiPath}/lists/${processCatalogId}/items/${childId}`)
                .version('v1.0')
                .patch(updatePayload);
              linkCount++;
            } catch(e) {
              console.warn(`Failed to link relationships for process ${hierarchyIndex}`, e);
            }
        }
        hierarchyIndex++;
      }
      results.push(`✓ Linked relationships for ${linkCount} processes`);

      // Import ProcessSteps items
      results.push(`Importing ${demoData.processSteps.length} process steps...`);
      let stepCount = 0;

      for (const step of demoData.processSteps) {
        try {
          // Map the ProcessId from demo data to actual SharePoint item ID
          const actualProcessId = processIdMap[step.ProcessId];

          if (!actualProcessId) {
            results.push(`⚠ Skipped step for ProcessId ${step.ProcessId} (process not imported)`);
            continue;
          }

          const itemPayload = {
            fields: {
              ProcessId: actualProcessId,
              StepNumber: step.StepNumber,
              StepTitle: step.StepTitle,
              StepHint: step.StepHint
            }
          };

          await client
            .api(`${siteApiPath}/lists/${processStepsId}/items`)
            .version('v1.0')
            .post(itemPayload);

          stepCount++;

          // Add a small delay to avoid throttling
          await new Promise(resolve => setTimeout(resolve, 100));
        } catch (error) {
          results.push(`⚠ Failed to import step: ${step.StepTitle} - ${error.message}`);
        }
      }

      results.push(`✓ Imported ${stepCount} process steps`);

      return {
        success: true,
        message: `Successfully imported ${processCount} processes and ${stepCount} steps`,
        details: results
      };

    } catch (error) {
      console.error('Import error:', error);
      return {
        success: false,
        message: `Error during import: ${error.message || error.toString()}`,
        details: results
      };
    }
  }
}
