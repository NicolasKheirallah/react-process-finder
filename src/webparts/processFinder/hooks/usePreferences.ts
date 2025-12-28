import { useState, useEffect } from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { OneDrivePreferencesService } from '../../../services/OneDrivePreferencesService';
import { ViewDensity, ViewMode } from '../../../models/IViewSettings';
import { IRecentSearch } from './useProcessFinder';
import { ToastUtils } from '../../../utils/ToastUtils';

export interface IPreferencesState {
  favorites: number[];
  pinnedProcesses: number[];
  recentlyViewedProcessIds: number[];
  viewDensity: ViewDensity;
  viewMode: ViewMode;
  recentSearches: IRecentSearch[];
  showRecentSearches: boolean;
  gridColumns: string;
}

export const usePreferences = (context: WebPartContext) => {
  const [preferences, setPreferences] = useState<IPreferencesState>({
    favorites: [],
    pinnedProcesses: [],
    recentlyViewedProcessIds: [],
    viewDensity: 'comfortable',
    viewMode: 'grid',
    recentSearches: [],
    showRecentSearches: false,
    gridColumns: 'auto'
  });

  // Load preferences on mount
  useEffect(() => {
    OneDrivePreferencesService.loadPreferences(context).then(prefs => {
      setPreferences(prev => ({
        ...prev,
        favorites: prefs.favoriteProcessIds,
        pinnedProcesses: prefs.pinnedProcessIds,
        recentlyViewedProcessIds: prefs.recentlyViewedProcessIds || [],
        viewDensity: prefs.viewDensity,
        viewMode: prefs.viewMode,
        recentSearches: prefs.recentSearches.map(s => ({
          query: s.query,
          timestamp: new Date(s.timestamp)
        }))
      }));
    }).catch(console.error);
  }, [context]);

  const actions = {
    handleToggleFavorite: async (processId: number): Promise<void> => {
      try {
        const newFavorites = await OneDrivePreferencesService.toggleFavorite(context, processId);
        setPreferences(prev => ({ ...prev, favorites: newFavorites }));
        ToastUtils.success(newFavorites.includes(processId) ? 'Added to favorites' : 'Removed from favorites');
      } catch (error) {
        console.error('Error toggling favorite:', error);
        ToastUtils.error('Failed to update favorites');
      }
    },

    handleTogglePin: async (processId: number): Promise<void> => {
      try {
        const newPinned = await OneDrivePreferencesService.togglePinned(context, processId);
        setPreferences(prev => ({ ...prev, pinnedProcesses: newPinned }));
        ToastUtils.success(newPinned.includes(processId) ? 'Process pinned' : 'Process unpinned');
      } catch (error) {
        console.error('Error toggling pin:', error);
        ToastUtils.error('Failed to update pinned processes');
      }
    },

    handleDensityChange: async (density: ViewDensity): Promise<void> => {
      setPreferences(prev => ({ ...prev, viewDensity: density }));
      try {
        await OneDrivePreferencesService.setViewDensity(context, density);
      } catch (error) { console.error(error); }
    },

    handleViewModeChange: async (mode: ViewMode): Promise<void> => {
      setPreferences(prev => ({ ...prev, viewMode: mode }));
      try {
        await OneDrivePreferencesService.setViewMode(context, mode);
      } catch (error) { console.error(error); }
    },

    handleGridColumnsChange: (columns: string): void => {
      setPreferences(prev => ({ ...prev, gridColumns: columns }));
    },
    
    addToRecentlyViewed: async (processId: number): Promise<void> => {
       try {
           const newRecent = await OneDrivePreferencesService.addRecentlyViewed(context, processId);
           setPreferences(prev => ({ ...prev, recentlyViewedProcessIds: newRecent }));
       } catch (err) {
           console.error('Error saving recently viewed:', err);
       }
    },

    addRecentSearch: (query: string): void => {
      if (query.trim().length < 3) return;
      
      const newSearch: IRecentSearch = { query: query.trim(), timestamp: new Date() };
      setPreferences(prev => {
        // Only add if not already at the top
        if (prev.recentSearches.length > 0 && prev.recentSearches[0].query === newSearch.query) {
           return prev;
        }
        
        const filtered = prev.recentSearches.filter(s => s.query !== newSearch.query);
        const updated = [newSearch, ...filtered].slice(0, 5);
        return { ...prev, recentSearches: updated };
      });
      
      OneDrivePreferencesService.addRecentSearch(context, query.trim()).catch(console.error);
    },
    
    setShowRecentSearches: (show: boolean) => setPreferences(prev => ({ ...prev, showRecentSearches: show })),
    
    // Bulk setters (used by bulk operations in parent)
    setFavorites: (ids: number[]) => setPreferences(prev => ({ ...prev, favorites: ids })),
    setPinned: (ids: number[]) => setPreferences(prev => ({ ...prev, pinnedProcesses: ids }))
  };

  return { preferences, preferenceActions: actions };
};
