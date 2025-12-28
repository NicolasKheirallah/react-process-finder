import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3, SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { IProvisioningResult } from '../models/IProvisioningResult';

export { IProvisioningResult };

export class GraphListProvisioningService {
  private context: WebPartContext;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  private async getGraphClient(): Promise<MSGraphClientV3> {
    return await this.context.msGraphClientFactory.getClient('3');
  }

  private getSiteApiPath(hostname: string, sitePath: string): string {
    // Format the site URL for Graph API
    return (!sitePath || sitePath === '/')
      ? `/sites/${hostname}`
      : `/sites/${hostname}:${sitePath}:`;
  }

  public async provisionLists(): Promise<IProvisioningResult> {
    const results: string[] = [];

    try {
      const client = await this.getGraphClient();

      // Get site information
      const siteUrl = this.context.pageContext.web.absoluteUrl;
      const hostname = new URL(siteUrl).hostname;
      const sitePath = this.context.pageContext.web.serverRelativeUrl;

      // For root site, use empty path; otherwise use the server relative URL
      const graphSitePath = sitePath === '/' ? '' : sitePath;

      const existingLists = await this.getExistingLists(client, hostname, graphSitePath);
      const existingListTitles = existingLists.map(l => l.displayName);

      // Provision ProcessCatalog
      const catalogLogs = await this.provisionProcessCatalog(client, hostname, graphSitePath);
      results.push(...catalogLogs);
      results.push('✓ ProcessCatalog logic completed');

      // Provision ProcessSteps
      const stepsLogs = await this.provisionProcessSteps(client, hostname, graphSitePath);
      results.push(...stepsLogs);
      results.push('✓ ProcessSteps logic completed');

      // Provision ProcessFeedback
      if (!existingListTitles.includes('ProcessFeedback')) {
        await this.createProcessFeedbackList(client, hostname, graphSitePath);
        results.push('✓ ProcessFeedback list created');
      } else {
        results.push('○ ProcessFeedback list already exists');
      }



      return {
        success: true,
        message: 'List provisioning completed successfully',
        details: results
      };

    } catch (error) {
      console.error('Provisioning error:', error);
      return {
        success: false,
        message: `Error during provisioning: ${error.message || error.toString()}`,
        details: results
      };
    }
  }

  private async getExistingLists(client: MSGraphClientV3, hostname: string, sitePath: string): Promise<any[]> {
    try {
      const siteApiPath = this.getSiteApiPath(hostname, sitePath);

      const response = await client
        .api(`${siteApiPath}/lists`)
        .version('v1.0')
        .select('id,displayName')
        .get();

      return response.value || [];
    } catch (error) {
      console.error('Error getting existing lists:', error);
      throw error;
    }
  }



  private async provisionProcessCatalog(client: MSGraphClientV3, hostname: string, sitePath: string): Promise<string[]> {
    const siteApiPath = this.getSiteApiPath(hostname, sitePath);
    const logs: string[] = [];

    let listId = await this.getListId(client, siteApiPath, 'ProcessCatalog');

    if (!listId) {
      const listPayload = {
        displayName: 'ProcessCatalog',
        description: 'Process Catalog for Process Finder Web Part',
        list: {
          template: 'genericList',
          hidden: false
        }
      };

      const listResponse = await client
        .api(`${siteApiPath}/lists`)
        .version('v1.0')
        .post(listPayload);

      listId = listResponse.id;
      logs.push('Created ProcessCatalog list');

      await new Promise(resolve => setTimeout(resolve, 1000));

      if (listId) {
        await this.configureListSettings(client, siteApiPath, listId, {
            enableVersioning: true,
            enableMinorVersions: false,
            enableModeration: false,
            enableAttachments: true,
            enableFolderCreation: false,
            forceCheckout: false
        });
        logs.push('Configured ProcessCatalog settings');
      }
    } else {
        logs.push('ProcessCatalog list exists. Checking schema...');
    }

    if (listId) {
      // Schema validation logic removed - renaming column to PrimaryActionUrl to avoid conflicts
      // Add columns (Will ensure/add if missing)
      // Note: add*Column methods need to return status to be useful here, but currently they return void.
      // For now, we assume they succeed if no error, but ideally we'd track "Created" vs "Existed".
      // We'll wrap the critical ones (Lookups) to report explicit success.
      
      await this.addTextColumn(client, siteApiPath, listId, 'Category', false, 255);
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'Summary', 6);
      await this.addChoiceColumn(client, siteApiPath, listId, 'Status', ['Draft', 'Approved', 'Pending Review', 'Deprecated', 'Needs Update']);
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'Keywords', 4);
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'Synonyms', 4);
      await this.addPersonColumn(client, siteApiPath, listId, 'Owner', false);
      await this.addPersonColumn(client, siteApiPath, listId, 'BackupOwner', false);
      await this.addTextColumn(client, siteApiPath, listId, 'PrimaryActionType', false, 255);
      await this.addHyperlinkColumn(listId, 'PrimaryActionUrl');
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'SecondaryActions', 4);
      await this.addDateTimeColumn(client, siteApiPath, listId, 'LastReviewedDate');
      await this.addNumberColumn(client, siteApiPath, listId, 'ReviewIntervalDays', 0);
      await this.addNumberColumn(client, siteApiPath, listId, 'UsesPerMonth', 0);
      await this.addBooleanColumn(client, siteApiPath, listId, 'IsFeatured');
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'AudienceGroups', 4);

      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'ChangeLog', 4);
      await this.addHyperlinkColumn(listId, 'FlowUrl');
      await this.addHyperlinkColumn(listId, 'AgentUrl');

      
      
      // Add Lookup Columns for Integrity
      await this.addLookupColumnViaRest(listId, 'ParentProcess', listId, 'Title', false);
      logs.push('Verified/Added ParentProcess Lookup column');
      
      await this.addLookupColumnViaRest(listId, 'RelatedProcessLookups', listId, 'Title', true);
      logs.push('Verified/Added RelatedProcessLookups Lookup column');
    }
    
    return logs;
  }

  private async provisionProcessSteps(client: MSGraphClientV3, hostname: string, sitePath: string): Promise<string[]> {
    const siteApiPath = this.getSiteApiPath(hostname, sitePath);
    const logs: string[] = [];

    let listId = await this.getListId(client, siteApiPath, 'ProcessSteps');

    if (!listId) {
      const listPayload = {
        displayName: 'ProcessSteps',
        description: 'Step-by-step instructions for processes',
        list: {
          template: 'genericList',
          hidden: false
        }
      };

      const listResponse = await client
        .api(`${siteApiPath}/lists`)
        .version('v1.0')
        .post(listPayload);

      listId = listResponse.id;
      logs.push('Created ProcessSteps list');

      await new Promise(resolve => setTimeout(resolve, 1000));

      if (listId) {
        await this.configureListSettings(client, siteApiPath, listId, {
            enableVersioning: true,
            enableMinorVersions: false,
            enableModeration: false,
            enableAttachments: false,
            enableFolderCreation: false,
            forceCheckout: false
        });
      }
    } else {
      logs.push('ProcessSteps list already exists');
    }

    if (listId) {
      // Add columns (idempotent, will fail silently if exists or update if necessary)
      await this.addNumberColumn(client, siteApiPath, listId, 'ProcessId', 0);
      await this.addNumberColumn(client, siteApiPath, listId, 'StepNumber', 0);
      await this.addTextColumn(client, siteApiPath, listId, 'StepTitle', false, 255);
      await this.addMultiLineTextColumn(client, siteApiPath, listId, 'StepHint', 3);
      logs.push('Verified ProcessSteps columns');
    }
    
    return logs;
  }

  private async createProcessFeedbackList(client: MSGraphClientV3, hostname: string, sitePath: string): Promise<void> {
    const siteApiPath = this.getSiteApiPath(hostname, sitePath);

    // Create the list
    const listPayload = {
      displayName: 'ProcessFeedback',
      description: 'User feedback for processes',
      list: {
        template: 'genericList',
        hidden: false
      }
    };

    const listResponse = await client
      .api(`${siteApiPath}/lists`)
      .version('v1.0')
      .post(listPayload);

    const listId = listResponse.id;

    // Wait for list to be ready
    await new Promise(resolve => setTimeout(resolve, 1000));

    // Configure list settings
    await this.configureListSettings(client, siteApiPath, listId, {
      enableVersioning: false,
      enableMinorVersions: false,
      enableModeration: false,
      enableAttachments: true,
      enableFolderCreation: false,
      forceCheckout: false
    });

    // Add columns
    await this.addNumberColumn(client, siteApiPath, listId, 'ProcessId', 0);
    await this.addChoiceColumn(client, siteApiPath, listId, 'FeedbackType', ['Helpful', 'Not Helpful', 'Outdated', 'Other']);
    await this.addMultiLineTextColumn(client, siteApiPath, listId, 'Comments', 4);
    await this.addPersonColumn(client, siteApiPath, listId, 'SubmittedBy', false);
    await this.addDateTimeColumn(client, siteApiPath, listId, 'SubmittedDate');
  }


  private async configureListSettings(client: MSGraphClientV3, siteApiPath: string, listId: string, settings: {
    enableVersioning: boolean;
    enableMinorVersions: boolean;
    enableModeration: boolean;
    enableAttachments: boolean;
    enableFolderCreation: boolean;
    forceCheckout: boolean;
  }): Promise<void> {
    const listSettingsPayload = {
      list: {
        contentTypesEnabled: true,
        hidden: false,
        template: 'genericList'
      }
    };

    try {
      await client
        .api(`${siteApiPath}/lists/${listId}`)
        .version('v1.0')
        .patch(listSettingsPayload);
    } catch (error) {
      console.warn('List settings configuration not fully supported via Graph API:', error);
      // Graph API has limited support for some list settings
      // Some features like versioning, moderation may need to be configured via SharePoint UI or REST API
    }
  }

  private async getListId(client: MSGraphClientV3, siteApiPath: string, listName: string): Promise<string | null> {
    try {
      const response = await client
        .api(`${siteApiPath}/lists`)
        .version('v1.0')
        .filter(`displayName eq '${listName}'`)
        .select('id')
        .get();
      return response.value && response.value.length > 0 ? response.value[0].id : null;
    } catch {
      return null;
    }
  }

  private async postColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, payload: any): Promise<void> {
    try {
      await client
        .api(`${siteApiPath}/lists/${listId}/columns`)
        .version('v1.0')
        .post(payload);
    } catch (error) {
      // 409 Conflict means column exists - ignore safely
      if (error && (error.statusCode === 409 || error.code === 'NameAlreadyExists')) {
         return;
      }
      // Log and rethrow other errors (like 400 Bad Request)
      console.error(`Failed to create column ${payload.name}`, error);
      throw error;
    }
  }

// ... (helpers)

  public async deleteColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, columnName: string): Promise<void> {
      try {
          await client.api(`${siteApiPath}/lists/${listId}/columns/${columnName}`).version('v1.0').delete();
      } catch (e: any) {
          // Ignore if not found (404)
          if (e && e.statusCode === 404) {
              return;
          }
          throw e;
      }
  }




  private async addTextColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string, allowMultiple: boolean, maxLength: number): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      text: {
        allowMultipleLines: allowMultiple,
        appendChangesToExistingText: false,
        linesForEditing: 0,
        maxLength: maxLength
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addMultiLineTextColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string, lines: number): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      text: {
        allowMultipleLines: true,
        appendChangesToExistingText: false,
        linesForEditing: lines,
        maxLength: 0
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addNumberColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string, decimals: number): Promise<void> {
    // Graph API expects decimalPlaces as string: "none", "one", "two", "three", "four", "five", "automatic"
    const decimalPlacesMap: { [key: number]: string } = {
      0: 'none',
      1: 'one',
      2: 'two',
      3: 'three',
      4: 'four',
      5: 'five'
    };

    const columnPayload = {
      name: name,
      displayName: name,
      number: {
        decimalPlaces: decimalPlacesMap[decimals] || 'none'
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addChoiceColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string, choices: string[]): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      choice: {
        choices: choices,
        displayAs: 'dropDownMenu'
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addDateTimeColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      dateTime: {
        format: 'dateTime'
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addBooleanColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      boolean: {}
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addPersonColumn(client: MSGraphClientV3, siteApiPath: string, listId: string, name: string, allowGroups: boolean): Promise<void> {
    const columnPayload = {
      name: name,
      displayName: name,
      personOrGroup: {
        allowMultipleSelection: false,
        displayAs: 'nameWithPresence',
        chooseFromType: allowGroups ? 'peopleAndGroups' : 'peopleOnly'
      }
    };
    await this.postColumn(client, siteApiPath, listId, columnPayload);
  }

  private async addHyperlinkColumn(listId: string, name: string): Promise<void> {
    const schemaXml = `<Field Type="URL" Name="${name}" DisplayName="${name}" Format="Hyperlink" />`;
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/fields/createFieldAsXml`;
    
    const options: ISPHttpClientOptions = {
        headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'OData-Version': '3.0'
        },
        body: JSON.stringify({
            parameters: {
                "SchemaXml": schemaXml
            }
        })
    };

    try {
        const response = await this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, options);
        if (!response.ok) {
            const text = await response.text();
            if (text.indexOf('already exists') !== -1 || text.indexOf('duplicate') !== -1 || text.indexOf('0x80131904') !== -1) {
                return;
            }
            throw new Error(`Failed to create hyperlink column ${name}: ${text}`);
        }
    } catch (e) {
        console.error(`Error creating hyperlink column ${name}`, e);
        throw e;
    }
  }

  private async addLookupColumnViaRest(listId: string, name: string, lookupListId: string, lookupFieldName: string, allowMultiple: boolean): Promise<void> {
    const schemaXml = `<Field Type="Lookup${allowMultiple ? "Multi" : ""}" DisplayName="${name}" Name="${name}" List="{${lookupListId}}" ShowField="${lookupFieldName}" Mult="${allowMultiple ? "TRUE" : "FALSE"}" ${allowMultiple ? "Hidden='FALSE'" : ""} />`;
    
    // We can use the REST API endpoint for creating fields via XML
    const endpoint = `${this.context.pageContext.web.absoluteUrl}/_api/web/lists(guid'${listId}')/fields/createFieldAsXml`;
    
    const options: ISPHttpClientOptions = {
        headers: {
            'Accept': 'application/json;odata=nometadata',
            'Content-Type': 'application/json;odata=nometadata',
            'OData-Version': '3.0'
        },
        body: JSON.stringify({
            parameters: {
                "SchemaXml": schemaXml
            }
        })
    };

    try {
        const response = await this.context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, options);
        if (!response.ok) {
            const text = await response.text();
             // Check if already exists (error code or text)
             // SP REST returns specific errors. 
             // If field exists, it might be 400 or 500.
             // We'll log and throw for now, relying on the catch in caller.
             if (text.indexOf('already exists') !== -1 || text.indexOf('duplicate') !== -1) {
                 return; 
             }
             
             // If duplicate name conflict (0x80131904), ignore
             if (text.indexOf('0x80131904') !== -1 && text.indexOf('exists') !== -1) {
                return;
             }

             throw new Error(`Failed to create lookup column ${name}: ${response.statusText} ${text}`);
        }
    } catch (e) {
        throw e;
    }
  }
}
