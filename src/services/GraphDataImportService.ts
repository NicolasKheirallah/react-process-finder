import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IProvisioningResult } from '../models/IProvisioningResult';
import demoData from '../data/demo-data.json';

export class GraphDataImportService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  public async importDemoData(): Promise<IProvisioningResult> {
    const results: string[] = [];
    let processIdMap: { [oldId: number]: number } = {};

    try {
      // 1. Verify Lists Exist
      const processCatalogUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('ProcessCatalog')`;
      const processStepsUrl = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists/GetByTitle('ProcessSteps')`;

      try {
        await this.context.spHttpClient.get(processCatalogUrl, SPHttpClient.configurations.v1);
        await this.context.spHttpClient.get(processStepsUrl, SPHttpClient.configurations.v1);
        results.push('Found required SharePoint lists');
      } catch (e) {
        return {
          success: false,
          message: 'Required lists not found. Please provision lists first.',
          details: results
        };
      }

      // 2. Import Processes
      results.push(`Importing ${demoData.processCatalog.length} processes...`);
      let processCount = 0;

      for (const process of demoData.processCatalog) {
        try {
          // Parse secondary actions if it's a string
          let secondaryActions = process.SecondaryActions;
          if (typeof secondaryActions === 'string') {
            try {
              JSON.parse(secondaryActions);
            } catch {
              secondaryActions = '[]';
            }
          }

          // Build payload using standard SharePoint REST format (PascalCase for Hyperlinks)
          const fields: any = {
            Title: process.Title,
            Category: process.Category,
            Summary: process.Summary,
            Status: process.Status,
            Keywords: process.Keywords,
            Synonyms: process.Synonyms,
            PrimaryActionType: process.PrimaryActionType || 'External',
            UsesPerMonth: process.UsesPerMonth,
            IsFeatured: process.IsFeatured,
            AudienceGroups: process.AudienceGroups,
            ChangeLog: process.ChangeLog,
            // Optional fields
            SecondaryActions: secondaryActions,
            LastReviewedDate: process.LastReviewedDate,
            ReviewIntervalDays: process.ReviewIntervalDays
          };

          // Handle Hyperlink Columns (PascalCase Keys for SP REST)
          if (process.PrimaryActionUrl) {
             fields.PrimaryActionUrl = { Url: process.PrimaryActionUrl, Description: 'Open' };
          }
          if ((process as any).FlowUrl) {
             fields.FlowUrl = { Url: (process as any).FlowUrl, Description: 'Run Flow' };
          }
          if ((process as any).AgentUrl) {
             fields.AgentUrl = { Url: (process as any).AgentUrl, Description: 'Ask Agent' };
          }

          const response: SPHttpClientResponse = await this.context.spHttpClient.post(
            `${processCatalogUrl}/items`,
            SPHttpClient.configurations.v1,
            {
              headers: { 
                'Accept': 'application/json;odata=nometadata',
                'Content-type': 'application/json;odata=nometadata',
                'odata-version': ''
              },
              body: JSON.stringify(fields)
            }
          );

          if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`SharePoint REST Error: ${response.statusText} - ${errorText}`);
          }

          const createdItem = await response.json();
          processIdMap[processCount] = createdItem.Id; // Mapping Index -> SHAREPOINT ID
          processCount++;

        } catch (error) {
          results.push(`⚠ Failed to import process: ${process.Title} - ${error.message}`);
        }
      }

      results.push(`✓ Imported ${processCount} processes`);

      // 3. Link Relationships (Parent/Child + Related)
      results.push('Linking parent/child relationships and related processes...');
      let linkCount = 0;
      
      // Create Title -> ID map for resolving related processes by name
      const titleToIdMap: { [title: string]: number } = {};
      let pIndex = 0;
      for (const process of demoData.processCatalog) {
          const id = processIdMap[pIndex];
          if (id && process.Title) {
              titleToIdMap[process.Title.trim()] = id;
          }
          pIndex++;
      }

      let hierarchyIndex = 0;
      for (const process of demoData.processCatalog) {
        const childId = processIdMap[hierarchyIndex];
        const parentIdRef = (process as any).ParentId;
        const relatedRef = process.RelatedProcesses;
        
        let shouldUpdate = false;
        let updateFields: any = {};

        // Link Parent
        if (parentIdRef !== undefined && parentIdRef !== null) {
          const parentId = processIdMap[parentIdRef]; 
          if (childId && parentId) {
             updateFields.ParentProcessLookupId = parentId; 
             shouldUpdate = true;
          }
        }
        
        // Link Related (Multi-Lookup)
        if (relatedRef && typeof relatedRef === 'string') {
            const relatedNames = relatedRef.split(/[;,]+/).map(s => s.trim()).filter(s => s);
            const relatedIds: number[] = [];
            
            for (const name of relatedNames) {
                const rId = titleToIdMap[name];
                if (rId) relatedIds.push(rId);
            }
            
            if (relatedIds.length > 0) {
                updateFields.RelatedProcessLookupsId = { results: relatedIds }; // POST/PATCH format for multi-lookup
                shouldUpdate = true;
            }
        }

        if (shouldUpdate && childId) {
            try {
              // Using POST to 'validateUpdateListItem' or MERGE is standard, 
              // but standard PATCH on /items(id) works for modern lists
              await this.context.spHttpClient.post(
                `${processCatalogUrl}/items(${childId})`,
                SPHttpClient.configurations.v1,
                {
                    headers: {
                        'X-HTTP-Method': 'MERGE',
                        'If-Match': '*',
                        'Content-type': 'application/json;odata=nometadata'
                    },
                    body: JSON.stringify(updateFields)
                }
              );
              linkCount++;
            } catch(e) {
              console.warn(`Failed to link relationships for process ${hierarchyIndex}`, e);
            }
        }
        hierarchyIndex++;
      }
      results.push(`✓ Linked relationships for ${linkCount} processes`);

      // 4. Import Steps
      results.push(`Importing ${demoData.processSteps.length} process steps...`);
      let stepCount = 0;

      for (const step of demoData.processSteps) {
        try {
          const actualProcessId = processIdMap[step.ProcessId];

          if (!actualProcessId) {
            results.push(`⚠ Skipped step for ProcessId ${step.ProcessId} (process not imported)`);
            continue;
          }

          const stepPayload = {
              ProcessId: actualProcessId,
              StepNumber: step.StepNumber,
              StepTitle: step.StepTitle, // Ensure this matches internal name
              Title: step.StepTitle, // Title is required usually
              StepHint: step.StepHint
          };

          await this.context.spHttpClient.post(
            `${processStepsUrl}/items`,
            SPHttpClient.configurations.v1,
            {
                headers: {
                    'Accept': 'application/json;odata=nometadata',
                    'Content-type': 'application/json;odata=nometadata'
                },
                body: JSON.stringify(stepPayload)
            }
          );

          stepCount++;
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
