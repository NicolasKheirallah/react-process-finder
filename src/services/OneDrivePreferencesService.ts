import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { ViewDensity, ViewMode } from '../models/IViewSettings';

/**
 * User preferences stored in OneDrive
 */
export interface IOneDriveUserPreferences {
  favoriteProcessIds: number[];
  pinnedProcessIds: number[];
  recentlyViewedProcessIds: number[];
  viewDensity: ViewDensity;
  viewMode: ViewMode;
  recentSearches: Array<{
    query: string;
    timestamp: string;
  }>;
  lastUpdated: string;
}

/**
 * Service to manage user preferences in OneDrive approot folder
 * Uses Microsoft Graph API to store/retrieve JSON file
 */
export class OneDrivePreferencesService {
  private static readonly PREFERENCES_FILE = 'process-finder-preferences.json';
  private static cache: IOneDriveUserPreferences | null = null;
  private static cacheTimestamp: number = 0;
  private static readonly CACHE_DURATION = 60000; // 1 minute cache

  /**
   * Get default preferences
   */
  private static getDefaultPreferences(): IOneDriveUserPreferences {
    return {
      favoriteProcessIds: [],
      pinnedProcessIds: [],
      recentlyViewedProcessIds: [],
      viewDensity: 'comfortable',
      viewMode: 'grid',
      recentSearches: [],
      lastUpdated: new Date().toISOString()
    };
  }

  /**
   * Get MS Graph Client from context
   */
  private static async getGraphClient(context: WebPartContext): Promise<MSGraphClientV3> {
    return await context.msGraphClientFactory.getClient('3');
  }

  /**
   * Check if cache is valid
   */
  private static isCacheValid(): boolean {
    if (!this.cache) return false;
    const now = Date.now();
    return (now - this.cacheTimestamp) < this.CACHE_DURATION;
  }

  /**
   * Get the ProcessFinder folder ID in OneDrive root
   * Creates the folder if it doesn't exist
   */
  private static async getAppFolder(graphClient: MSGraphClientV3): Promise<string> {
    const folderName = 'ProcessFinder';
    
    try {
      // Check if folder exists
      const response = await graphClient
        .api(`/me/drive/root:/${folderName}`)
        .get();
      
      return response.id;
    } catch (error) {
       // If 404, create it
       try {
         const createResponse = await graphClient
           .api('/me/drive/root/children')
           .post({
             "name": folderName,
             "folder": { },
             "@microsoft.graph.conflictBehavior": "rename"
           });
         return createResponse.id;
       } catch (createError) {
         console.error('Error creating ProcessFinder folder:', createError);
         throw new Error('Failed to create ProcessFinder folder');
       }
    }
  }

  /**
   * Get preferences file item ID if it exists
   */
  private static async getPreferencesFileId(
    graphClient: MSGraphClientV3,
    folderId: string
  ): Promise<string | null> {
    try {
      const response = await graphClient
        .api(`/me/drive/items/${folderId}/children`)
        .filter(`name eq '${this.PREFERENCES_FILE}'`)
        .get();

      if (response.value && response.value.length > 0) {
        return response.value[0].id;
      }
      return null;
    } catch (error) {
      console.error('Error checking for preferences file:', error);
      return null;
    }
  }

  /**
   * Load preferences from ProcessFinder folder
   */
  public static async loadPreferences(context: WebPartContext): Promise<IOneDriveUserPreferences> {
    // Return cached data if valid
    if (this.isCacheValid()) {
      return this.cache!;
    }

    try {
      const graphClient = await this.getGraphClient(context);
      const folderId = await this.getAppFolder(graphClient);
      const fileId = await this.getPreferencesFileId(graphClient, folderId);

      if (!fileId) {
        const defaults = this.getDefaultPreferences();
        this.cache = defaults;
        this.cacheTimestamp = Date.now();
        return defaults;
      }

      // Download the file content
      const response = await graphClient
        .api(`/me/drive/items/${fileId}/content`)
        .get();

      const preferences = typeof response === 'string' ? JSON.parse(response) : response;

      this.cache = preferences;
      this.cacheTimestamp = Date.now();
      return preferences;

    } catch (error) {
      console.error('OneDrivePreferencesService: Error loading preferences:', error);
      // Fallback to localStorage if OneDrive fails
      return this.loadFromLocalStorage();
    }
  }

  /**
   * Save preferences to OneDrive ProcessFinder folder
   * Uses simple file upload approach compatible with SPFx Graph client
   */
  public static async savePreferences(
    context: WebPartContext,
    preferences: IOneDriveUserPreferences
  ): Promise<void> {
    try {
      preferences.lastUpdated = new Date().toISOString();

      const graphClient = await this.getGraphClient(context);
      const folderId = await this.getAppFolder(graphClient);
      const content = JSON.stringify(preferences, null, 2);

      // Use PUT to /me/drive/items/{folderId}:/{filename}:/content for simple file upload
      await graphClient
        .api(`/me/drive/items/${folderId}:/${this.PREFERENCES_FILE}:/content`)
        .header('Content-Type', 'text/plain')
        .put(content);

      // Update cache
      this.cache = preferences;
      this.cacheTimestamp = Date.now();

      // Also save to localStorage as backup
      this.saveToLocalStorage(preferences);

    } catch (error) {
      console.error('OneDrivePreferencesService: Error saving preferences:', error);
      // Fallback to localStorage if OneDrive fails
      this.saveToLocalStorage(preferences);
      // Don't throw - allow fallback to work silently
    }
  }

  /**
   * Fallback: Load from localStorage
   */
  private static loadFromLocalStorage(): IOneDriveUserPreferences {
    try {
      const favorites = JSON.parse(localStorage.getItem('processFinder_favorites') || '[]');
      const pinned = JSON.parse(localStorage.getItem('processFinder_pinned') || '[]');
      const recent = JSON.parse(localStorage.getItem('processFinder_recent') || '[]');
      const density = localStorage.getItem('processFinder_density') || 'comfortable';
      const viewMode = localStorage.getItem('processFinder_viewMode') || 'grid';
      const recentSearches = JSON.parse(localStorage.getItem('processFinder_recentSearches') || '[]');

      return {
        favoriteProcessIds: favorites,
        pinnedProcessIds: pinned,
        recentlyViewedProcessIds: recent,
        viewDensity: density as any,
        viewMode: viewMode as any,
        recentSearches: recentSearches,
        lastUpdated: new Date().toISOString()
      };
    } catch (error) {
      console.error('Error loading from localStorage:', error);
      return this.getDefaultPreferences();
    }
  }

  /**
   * Fallback: Save to localStorage
   */
  private static saveToLocalStorage(preferences: IOneDriveUserPreferences): void {
    try {
      localStorage.setItem('processFinder_favorites', JSON.stringify(preferences.favoriteProcessIds));
      localStorage.setItem('processFinder_pinned', JSON.stringify(preferences.pinnedProcessIds));
      localStorage.setItem('processFinder_recent', JSON.stringify(preferences.recentlyViewedProcessIds));
      localStorage.setItem('processFinder_density', preferences.viewDensity);
      localStorage.setItem('processFinder_viewMode', preferences.viewMode);
      localStorage.setItem('processFinder_recentSearches', JSON.stringify(preferences.recentSearches));
    } catch (error) {
      console.error('Error saving to localStorage:', error);
    }
  }

  /**
   * Update a single preference field
   */
  public static async updatePreference<K extends keyof IOneDriveUserPreferences>(
    context: WebPartContext,
    key: K,
    value: IOneDriveUserPreferences[K]
  ): Promise<void> {
    const preferences = await this.loadPreferences(context);
    preferences[key] = value;
    await this.savePreferences(context, preferences);
  }

  /**
   * Toggle favorite
   */
  public static async toggleFavorite(context: WebPartContext, processId: number): Promise<number[]> {
    const preferences = await this.loadPreferences(context);
    const index = preferences.favoriteProcessIds.indexOf(processId);

    if (index > -1) {
      preferences.favoriteProcessIds.splice(index, 1);
    } else {
      preferences.favoriteProcessIds.push(processId);
    }

    await this.savePreferences(context, preferences);
    return preferences.favoriteProcessIds;
  }

  /**
   * Toggle pinned
   */
  public static async togglePinned(context: WebPartContext, processId: number): Promise<number[]> {
    const preferences = await this.loadPreferences(context);
    const index = preferences.pinnedProcessIds.indexOf(processId);

    if (index > -1) {
      preferences.pinnedProcessIds.splice(index, 1);
    } else {
      preferences.pinnedProcessIds.push(processId);
    }

    await this.savePreferences(context, preferences);
    return preferences.pinnedProcessIds;
  }

  /**
   * Add recently viewed
   */
  public static async addRecentlyViewed(context: WebPartContext, processId: number): Promise<number[]> {
    const preferences = await this.loadPreferences(context);

    // Remove if already exists
    preferences.recentlyViewedProcessIds = preferences.recentlyViewedProcessIds.filter(id => id !== processId);

    // Add to beginning
    preferences.recentlyViewedProcessIds.unshift(processId);

    // Keep only 10 most recent
    preferences.recentlyViewedProcessIds = preferences.recentlyViewedProcessIds.slice(0, 10);

    await this.savePreferences(context, preferences);
    return preferences.recentlyViewedProcessIds;
  }

  /**
   * Add recent search
   */
  public static async addRecentSearch(context: WebPartContext, query: string): Promise<void> {
    const preferences = await this.loadPreferences(context);

    // Remove if already exists
    preferences.recentSearches = preferences.recentSearches.filter(s => s.query !== query);

    // Add to beginning
    preferences.recentSearches.unshift({
      query,
      timestamp: new Date().toISOString()
    });

    // Keep only 5 most recent
    preferences.recentSearches = preferences.recentSearches.slice(0, 5);

    await this.savePreferences(context, preferences);
  }

  /**
   * Set view density
   */
  public static async setViewDensity(
    context: WebPartContext,
    density: 'compact' | 'comfortable' | 'cozy'
  ): Promise<void> {
    await this.updatePreference(context, 'viewDensity', density);
  }

  /**
   * Set view mode
   */
  public static async setViewMode(
    context: WebPartContext,
    mode: 'grid' | 'list'
  ): Promise<void> {
    await this.updatePreference(context, 'viewMode', mode);
  }

  /**
   * Clear cache (force reload on next access)
   */
  public static clearCache(): void {
    this.cache = null;
    this.cacheTimestamp = 0;
  }

  /**
   * Migrate from localStorage to OneDrive (one-time migration)
   */
  public static async migrateFromLocalStorage(context: WebPartContext): Promise<void> {
    try {
      // Load from localStorage
      const localPreferences = this.loadFromLocalStorage();

      // Save to OneDrive
      await this.savePreferences(context, localPreferences);
    } catch (error) {
      console.error('OneDrivePreferencesService: Migration failed:', error);
    }
  }
}
