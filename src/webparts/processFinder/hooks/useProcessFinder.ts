import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IProcess, ProcessCategory, SortOption } from '../../../models/IProcess';
import { ViewDensity, ViewMode } from '../../../models/IViewSettings';
import { ProcessService, IListValidationResult, IPermissionInfo } from '../../../services/ProcessService';
import { OneDrivePreferencesService } from '../../../services/OneDrivePreferencesService';
import { ProcessSearchUtils } from '../../../utils/ProcessSearchUtils';
import { ToastUtils } from '../../../utils/ToastUtils';
import { IAdvancedFilters } from '../../../components/AdvancedFiltersPanel';
import { parseUrlFilters, updateUrlFilters } from '../../../utils/UrlStateUtils';
import { AudienceService } from '../../../services/data/AudienceService';

export { ViewDensity, ViewMode };

export interface IRecentSearch {
  query: string;
  timestamp: Date;
}

export interface IProcessFinderState {
  processes: IProcess[];
  filteredProcesses: IProcess[];
  selectedProcess: IProcess | null;
  searchQuery: string;
  category: ProcessCategory;
  sortBy: SortOption;
  loading: boolean;
  error: string | null;
  favorites: number[];
  pinnedProcesses: number[];
  recentlyViewedProcessIds: number[];
  viewDensity: ViewDensity;
  viewMode: ViewMode;
  recentSearches: IRecentSearch[];
  showRecentSearches: boolean;
  isCommandPaletteOpen: boolean;
  isAdvancedFiltersPanelOpen: boolean;
  isShareDialogOpen: boolean;
  processToShare: IProcess | null;
  advancedFilters: IAdvancedFilters;
  bulkSelectionMode: boolean;
  selectedProcessIds: number[];
  processListId: string | null;
  listValidation: IListValidationResult | null;
  permissionInfo: IPermissionInfo | null;
  currentUserGroups: string[];
  // Pagination
  currentPage: number;
  pageSize: number;
}

export const useProcessFinder = (context: WebPartContext) => {
  const processServiceRef = React.useRef<ProcessService | null>(null);
  const audienceServiceRef = React.useRef<AudienceService | null>(null);
  const searchBoxRef = React.useRef<HTMLInputElement>(null);

  const [state, setState] = React.useState<IProcessFinderState>({
    processes: [],
    filteredProcesses: [],
    selectedProcess: null,
    searchQuery: '',
    category: ProcessCategory.All,
    sortBy: SortOption.MostUsed,
    loading: true,
    error: null,
    favorites: [],
    pinnedProcesses: [],
    recentlyViewedProcessIds: [],
    viewDensity: 'comfortable',
    viewMode: 'grid',
    recentSearches: [],
    showRecentSearches: false,
    isCommandPaletteOpen: false,
    isAdvancedFiltersPanelOpen: false,
    isShareDialogOpen: false,
    processToShare: null,
    advancedFilters: {
      selectedCategories: [],
      selectedStatuses: [],
      dateFrom: null,
      dateTo: null,
      showFavoritesOnly: false,
      showFeaturedOnly: false
    },
    bulkSelectionMode: false,
    selectedProcessIds: [],
    processListId: null,
    listValidation: null,
    permissionInfo: null,
    currentUserGroups: [],
    // Pagination
    currentPage: 1,
    pageSize: 25
  });

  // Initialize Services
  React.useEffect(() => {
    if (!processServiceRef.current) {
      processServiceRef.current = new ProcessService(context);
    }
    if (!audienceServiceRef.current) {
      audienceServiceRef.current = new AudienceService(context);
      // Fetch user groups for audience targeting
      audienceServiceRef.current.getUserGroups().then(groups => {
        if (groups && groups.length > 0) {
          setState(prev => ({ ...prev, currentUserGroups: groups }));
        }
      });
    }
  }, [context]);

  // Load user preferences and URL state
  React.useEffect(() => {
    const loadUserPreferences = async (): Promise<void> => {
      try {
        const preferences = await OneDrivePreferencesService.loadPreferences(context);
        
        // Parse URL filters first (they take priority)
        const urlFilters = parseUrlFilters();
        
        setState(prev => ({
          ...prev,
          favorites: preferences.favoriteProcessIds,
          pinnedProcesses: preferences.pinnedProcessIds,
          recentlyViewedProcessIds: preferences.recentlyViewedProcessIds || [],
          viewDensity: preferences.viewDensity,
          viewMode: preferences.viewMode,
          recentSearches: preferences.recentSearches.map(s => ({
            query: s.query,
            timestamp: new Date(s.timestamp)
          })),
          // Apply URL filters if they exist
          searchQuery: urlFilters.search || '',
          category: (urlFilters.category as ProcessCategory) || ProcessCategory.All,
          sortBy: (urlFilters.sort as SortOption) || SortOption.MostUsed,
          advancedFilters: {
            ...prev.advancedFilters,
            showFeaturedOnly: urlFilters.featured === 'true',
            selectedStatuses: urlFilters.status ? [urlFilters.status as import('../../../models/IProcess').ProcessStatus] : []
          }
        }));
      } catch (error) {
        console.error('Error loading user preferences:', error);
      }
    };
    loadUserPreferences();
  }, []);

  // Sync filters to URL when they change
  React.useEffect(() => {
    updateUrlFilters({
      search: state.searchQuery,
      category: state.category,
      sort: state.sortBy,
      status: state.advancedFilters.selectedStatuses[0],
      featured: state.advancedFilters.showFeaturedOnly ? 'true' : undefined
    });
  }, [state.searchQuery, state.category, state.sortBy, state.advancedFilters.selectedStatuses, state.advancedFilters.showFeaturedOnly]);

  // Load processes
  const loadProcesses = async (force: boolean = false): Promise<void> => {
    if (!processServiceRef.current) return;
    setState(prev => ({ ...prev, loading: true, error: null }));
    
    try {
      // First validate list exists and check permissions
      const [validation, permissions] = await Promise.all([
        processServiceRef.current.validateListExists(),
        processServiceRef.current.checkPermissions()
      ]);

      if (!validation.exists || validation.error) {
        setState(prev => ({
          ...prev,
          loading: false,
          error: validation.error || 'List validation failed',
          listValidation: validation,
          permissionInfo: permissions
        }));
        return;
      }

      if (!permissions.canRead) {
        setState(prev => ({
          ...prev,
          loading: false,
          error: 'You do not have permission to view this list. Please contact your administrator to request access.',
          listValidation: validation,
          permissionInfo: permissions
        }));
        return;
      }

      const [data, processListId] = await Promise.all([
        processServiceRef.current!.getProcesses(force),
        processServiceRef.current!.getProcessCatalogListId()
      ]);
      
      // Deduplicate
      const uniqueProcesses = data.filter((process, index, self) =>
        index === self.findIndex(p => p.id === process.id)
      );

      setState(prev => ({
        ...prev,
        processes: uniqueProcesses,
        filteredProcesses: ProcessSearchUtils.filterAndSortProcesses(
          uniqueProcesses,
          {
            category: prev.category,
            searchQuery: prev.searchQuery,
            sortBy: prev.sortBy,
            showMostUsedOnly: false
          }
        ),
        loading: false,
        error: null,
        processListId: processListId,
        listValidation: validation,
        permissionInfo: permissions
      }));
    } catch (error) {
      // Ignore abort errors
      if (error instanceof Error && error.name === 'AbortError') {
        return;
      }
      console.error('Error loading processes:', error);
      setState(prev => ({
        ...prev,
        loading: false,
        error: error instanceof Error ? error.message : 'An unexpected error occurred'
      }));
    }
  };

  React.useEffect(() => {
    loadProcesses();
    
    // Cleanup: cancel pending requests on unmount
    return () => {
      if (processServiceRef.current) {
        processServiceRef.current.cancelPendingRequests();
      }
    };
  }, []);

  // Deep link URL parsing - check for processId query param
  React.useEffect(() => {
    if (state.processes.length === 0 || state.loading) return;

    const url = new URL(window.location.href);
    const processIdParam = url.searchParams.get('processId');
    
    if (processIdParam) {
      const processId = parseInt(processIdParam, 10);
      if (!isNaN(processId)) {
        const process = state.processes.find(p => p.id === processId);
        if (process) {
          setState(prev => ({ ...prev, selectedProcess: process }));
          // Track usage via process service
          if (processServiceRef.current) {
            processServiceRef.current.incrementUsageCount(processId);
          }
        }
      }
    }
  }, [state.processes, state.loading]);

  // Filter and sort effect
  React.useEffect(() => {
    let filtered = [...state.processes];

    // Audience Targeting
    if (state.currentUserGroups.length > 0) {
      const userGroupsLower = state.currentUserGroups.map(g => g.toLowerCase());
      filtered = filtered.filter(p => {
        // If no audience defined, show to everyone
        if (!p.audienceGroups || p.audienceGroups.length === 0) return true;
        
        // Check for universal groups first
        const universalGroups = ['all employees', 'everyone', 'all staff', 'all users', 'public', 'all company'];
        const hasUniversal = p.audienceGroups.some(pg => universalGroups.includes(pg.trim().toLowerCase()));
        if (hasUniversal) return true;

        // Check if any process group matches user groups (case insensitive)
        return p.audienceGroups.some(pg => userGroupsLower.includes(pg.trim().toLowerCase()));
      });
    }

    if (state.category !== ProcessCategory.All) {
      filtered = filtered.filter(p => p.category === state.category);
    }

    if (state.advancedFilters.selectedCategories.length > 0) {
      filtered = filtered.filter(p => state.advancedFilters.selectedCategories.includes(p.category));
    }

    if (state.advancedFilters.selectedStatuses.length > 0) {
      filtered = filtered.filter(p => state.advancedFilters.selectedStatuses.includes(p.status));
    }

    if (state.advancedFilters.showFavoritesOnly) {
      filtered = filtered.filter(p => state.favorites.includes(p.id));
    }

    if (state.advancedFilters.showFeaturedOnly) {
      filtered = filtered.filter(p => p.isFeatured);
    }

    if (state.advancedFilters.dateFrom || state.advancedFilters.dateTo) {
      const fromDate = state.advancedFilters.dateFrom ? new Date(state.advancedFilters.dateFrom) : null;
      const toDate = state.advancedFilters.dateTo ? new Date(state.advancedFilters.dateTo) : null;

      filtered = filtered.filter(p => {
        if (!p.lastReviewedDate) return false;
        const reviewDate = p.lastReviewedDate;
        if (fromDate && reviewDate < fromDate) return false;
        if (toDate && reviewDate > toDate) return false;
        return true;
      });
    }

    if (state.searchQuery.trim()) {
      filtered = ProcessSearchUtils.searchProcesses(filtered, state.searchQuery);
    }

    filtered = ProcessSearchUtils.sortProcesses(filtered, state.sortBy);
    setState(prev => ({ ...prev, filteredProcesses: filtered }));
  }, [state.processes, state.searchQuery, state.category, state.sortBy, state.advancedFilters, state.favorites]);

  // Reset to page 1 when filters change
  React.useEffect(() => {
    setState(prev => ({ ...prev, currentPage: 1 }));
  }, [state.searchQuery, state.category, state.advancedFilters]);

  // Keyboard shortcut effect
  React.useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent): void => {
      if (e.key === '/' && document.activeElement?.tagName !== 'INPUT') {
        e.preventDefault();
        searchBoxRef.current?.focus();
      }
      if (e.key === 'Escape') {
        if (state.selectedProcess) {
          setState(prev => ({ ...prev, selectedProcess: null }));
        } else if (state.searchQuery) {
          setState(prev => ({ ...prev, searchQuery: '' }));
        }
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'k') {
        e.preventDefault();
        setState(prev => ({ ...prev, isCommandPaletteOpen: true }));
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [state.selectedProcess, state.searchQuery]);


  // Actions
  const actions = {
    handleRefresh: (): void => {
      if (processServiceRef.current) {
        processServiceRef.current.clearCache();
      }
      loadProcesses();
      ToastUtils.success('Processes refreshed');
    },

    handleSelectProcess: (process: IProcess): void => {
      setState(prev => ({ ...prev, selectedProcess: process }));
      OneDrivePreferencesService.addRecentlyViewed(context, process.id).catch(err => {
        console.error('Error saving recently viewed:', err);
      });
    },

    handleToggleFavorite: async (processId: number, e: React.MouseEvent): Promise<void> => {
      e.stopPropagation();
      try {
        const newFavorites = await OneDrivePreferencesService.toggleFavorite(context, processId);
        setState(prev => ({ ...prev, favorites: newFavorites }));
        ToastUtils.success(newFavorites.includes(processId) ? 'Added to favorites' : 'Removed from favorites');
      } catch (error) {
        console.error('Error toggling favorite:', error);
        ToastUtils.error('Failed to update favorites');
      }
    },

    handleTogglePin: async (processId: number, e: React.MouseEvent): Promise<void> => {
      e.stopPropagation();
      try {
        const newPinned = await OneDrivePreferencesService.togglePinned(context, processId);
        setState(prev => ({ ...prev, pinnedProcesses: newPinned }));
        ToastUtils.success(newPinned.includes(processId) ? 'Process pinned' : 'Process unpinned');
      } catch (error) {
        console.error('Error toggling pin:', error);
        ToastUtils.error('Failed to update pinned processes');
      }
    },

    handleShareLink: (process: IProcess, e: React.MouseEvent): void => {
      e.stopPropagation();
      setState(prev => ({ ...prev, isShareDialogOpen: true, processToShare: process }));
    },

    handleDensityChange: async (density: ViewDensity): Promise<void> => {
      setState(prev => ({ ...prev, viewDensity: density }));
      try {
        await OneDrivePreferencesService.setViewDensity(context, density);
      } catch (error) { console.error(error); }
    },

    handleViewModeChange: async (mode: ViewMode): Promise<void> => {
      setState(prev => ({ ...prev, viewMode: mode }));
      try {
        await OneDrivePreferencesService.setViewMode(context, mode);
      } catch (error) { console.error(error); }
    },

    handleSearchChange: (_: any, data: { value: string }): void => {
      const query = data.value;
      setState(prev => ({ ...prev, searchQuery: query }));
      
      // Only save to recent searches for meaningful queries
      if (query.trim().length >= 3) {
        // Use functional update pattern to avoid stale closure
        // The query is captured at call time, not setTimeout time
        const trimmedQuery = query.trim();
        setTimeout(() => {
          const newSearch: IRecentSearch = { query: trimmedQuery, timestamp: new Date() };
          setState(currentState => {
            // Only add if the search query still matches (user hasn't changed it)
            if (currentState.searchQuery.trim() === trimmedQuery) {
              const filtered = currentState.recentSearches.filter(s => s.query !== trimmedQuery);
              const updated = [newSearch, ...filtered].slice(0, 5);
              OneDrivePreferencesService.addRecentSearch(context, trimmedQuery).catch(console.error);
              return { ...currentState, recentSearches: updated };
            }
            return currentState;
          });
        }, 1000);
      }
    },
    
    // Explicit addRecentSearch if needed for click handlers
    addRecentSearch: (query: string): void => {
        const newSearch: IRecentSearch = { query, timestamp: new Date() };
        setState(prev => {
             const filtered = prev.recentSearches.filter(s => s.query !== query);
             const updated = [newSearch, ...filtered].slice(0, 5);
             return { ...prev, recentSearches: updated };
        });
        OneDrivePreferencesService.addRecentSearch(context, query).catch(console.error);
    },

    handleRecentSearchClick: (query: string): void => {
      setState(prev => ({ ...prev, searchQuery: query, showRecentSearches: false }));
    },

    toggleBulkSelectionMode: (): void => {
      setState(prev => ({
        ...prev,
        bulkSelectionMode: !prev.bulkSelectionMode,
        selectedProcessIds: !prev.bulkSelectionMode ? [] : prev.selectedProcessIds
      }));
    },

    handleProcessCheckboxChange: (processId: number, checked: boolean): void => {
      setState(prev => ({
        ...prev,
        selectedProcessIds: checked
          ? [...prev.selectedProcessIds, processId]
          : prev.selectedProcessIds.filter(id => id !== processId)
      }));
    },

    handleSelectAll: (): void => {
      setState(prev => ({
        ...prev,
        selectedProcessIds: prev.filteredProcesses.map(p => p.id)
      }));
    },

    handleDeselectAll: (): void => {
      setState(prev => ({ ...prev, selectedProcessIds: [] }));
    },

    handleBulkAddToFavorites: async (): Promise<void> => {
      try {
        const preferences = await OneDrivePreferencesService.loadPreferences(context);
        const newFavorites = Array.from(new Set([...preferences.favoriteProcessIds, ...state.selectedProcessIds]));
        preferences.favoriteProcessIds = newFavorites;
        await OneDrivePreferencesService.savePreferences(context, preferences);
        setState(prev => ({ ...prev, favorites: newFavorites, selectedProcessIds: [], bulkSelectionMode: false }));
        ToastUtils.success(`Added ${state.selectedProcessIds.length} processes to favorites`);
      } catch (error) { ToastUtils.error('Failed to add processes to favorites'); }
    },

    handleBulkRemoveFromFavorites: async (): Promise<void> => {
      try {
        const preferences = await OneDrivePreferencesService.loadPreferences(context);
        const newFavorites = preferences.favoriteProcessIds.filter(id => !state.selectedProcessIds.includes(id));
        preferences.favoriteProcessIds = newFavorites;
        await OneDrivePreferencesService.savePreferences(context, preferences);
        setState(prev => ({ ...prev, favorites: newFavorites, selectedProcessIds: [], bulkSelectionMode: false }));
        ToastUtils.success(`Removed ${state.selectedProcessIds.length} processes from favorites`);
      } catch (error) { ToastUtils.error('Failed to remove processes from favorites'); }
    },

    handleBulkPin: async (): Promise<void> => {
      try {
        const preferences = await OneDrivePreferencesService.loadPreferences(context);
        const newPinned = Array.from(new Set([...preferences.pinnedProcessIds, ...state.selectedProcessIds]));
        preferences.pinnedProcessIds = newPinned;
        await OneDrivePreferencesService.savePreferences(context, preferences);
        setState(prev => ({ ...prev, pinnedProcesses: newPinned, selectedProcessIds: [], bulkSelectionMode: false }));
        ToastUtils.success(`Pinned ${state.selectedProcessIds.length} processes`);
      } catch (error) { ToastUtils.error('Failed to pin processes'); }
    },

    handleBulkUnpin: async (): Promise<void> => {
      try {
        const preferences = await OneDrivePreferencesService.loadPreferences(context);
        const newPinned = preferences.pinnedProcessIds.filter(id => !state.selectedProcessIds.includes(id));
        preferences.pinnedProcessIds = newPinned;
        await OneDrivePreferencesService.savePreferences(context, preferences);
        setState(prev => ({ ...prev, pinnedProcesses: newPinned, selectedProcessIds: [], bulkSelectionMode: false }));
        ToastUtils.success(`Unpinned ${state.selectedProcessIds.length} processes`);
      } catch (error) { ToastUtils.error('Failed to unpin processes'); }
    },

    // Submit feedback for a process
    handleSubmitFeedback: async (processId: number, feedbackType: import('../../../models/IProcess').FeedbackType, comments?: string): Promise<void> => {
      if (!processServiceRef.current) return;
      try {
        await processServiceRef.current.submitFeedback(processId, feedbackType, comments);
        ToastUtils.success('Feedback submitted successfully');
      } catch (error) {
        console.error('Error submitting feedback:', error);
        ToastUtils.error('Failed to submit feedback');
      }
    },
    
    // Setters for direct state manipulation from sub-components
    setCategory: (category: ProcessCategory) => setState(prev => ({ ...prev, category })),
    setIsCommandPaletteOpen: (isOpen: boolean) => setState(prev => ({ ...prev, isCommandPaletteOpen: isOpen })),
    setIsAdvancedFiltersPanelOpen: (isOpen: boolean) => setState(prev => ({ ...prev, isAdvancedFiltersPanelOpen: isOpen })),
    setAdvancedFilters: (filters: IAdvancedFilters) => setState(prev => ({ ...prev, advancedFilters: filters })),
    setIsShareDialogOpen: (isOpen: boolean) => setState(prev => ({ ...prev, isShareDialogOpen: isOpen })),
    setSelectedProcess: (process: IProcess | null) => setState(prev => ({ ...prev, selectedProcess: process })),
    setShowRecentSearches: (show: boolean) => setState(prev => ({ ...prev, showRecentSearches: show })),
    setProcessToShare: (process: IProcess | null) => setState(prev => ({ ...prev, processToShare: process })),

    // Pagination actions
    setCurrentPage: (page: number) => setState(prev => ({ ...prev, currentPage: page })),
    setPageSize: (size: number) => setState(prev => ({ ...prev, pageSize: size, currentPage: 1 })),

  };

  return { state, actions, refs: { processServiceRef, searchBoxRef } };
};
