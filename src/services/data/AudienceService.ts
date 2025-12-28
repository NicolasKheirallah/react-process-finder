import { WebPartContext } from '@microsoft/sp-webpart-base';

export class AudienceService {
  private context: WebPartContext;
  private userGroups: string[] | null = null;
  private isEnabled: boolean = false;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /**
   * Fetch current user's group memberships (cached)
   */
  public async getUserGroups(): Promise<string[]> {
    if (this.userGroups) return this.userGroups;

    try {
      const client = await this.context.msGraphClientFactory.getClient('3');
      // Get transitive member groups (security groups, M365 groups)
      // Using /me/transitiveMemberOf to get all nested group memberships
      const response = await client.api('/me/transitiveMemberOf')
        .version('v1.0')
        .select('displayName,id')
        .top(999)
        .get();
      
      interface IGraphGroup {
        id: string;
        displayName?: string;
      }

      this.userGroups = (response.value as IGraphGroup[])
        .map(g => g.displayName)
        .filter((n): n is string => !!n);
      
      this.isEnabled = true;
      return this.userGroups || [];
    } catch (e) {
      console.warn('Failed to fetch user groups for audience targeting. Feature will be disabled.', e);
      this.isEnabled = false;
      return [];
    }
  }

  /**
   * Check if user is in any of the target audience groups
   * Returns true if:
   * 1. Process has no audience restrictions (empty array)
   * 2. Audience targeting failed to initialize (graceful fallback)
   * 3. User is a member of at least one specified group
   */
  public async isAudienceMatch(processAudienceGroups: string[]): Promise<boolean> {
    // No restriction -> Accessible to all
    if (!processAudienceGroups || processAudienceGroups.length === 0) return true;

    const userGroups = await this.getUserGroups();
    
    // If we couldn't fetch groups (e.g. permission error), default to Showing Content 
    // to avoid hiding potentially important info due to technical errors.
    // Alternatively, strict mode would hide it. We'll be permissive here.
    if (!this.isEnabled) return true;

    // Check intersection (case-insensitive)
    return processAudienceGroups.some(targetGroup => 
      userGroups.some(userGroup => userGroup.toLowerCase() === targetGroup.trim().toLowerCase())
    );
  }
}
