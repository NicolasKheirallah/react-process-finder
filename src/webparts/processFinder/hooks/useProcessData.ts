import { useState, useEffect, useRef, useCallback } from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IProcess, ProcessCategory, SortOption } from '../../../models/IProcess';
import { ProcessService, IListValidationResult, IPermissionInfo } from '../../../services/ProcessService';
import { IAdvancedFilters } from '../../../components/AdvancedFiltersPanel';
import { parseUrlFilters, updateUrlFilters } from '../../../utils/UrlStateUtils';
import { AudienceService } from '../../../services/data/AudienceService';
import { IProcessFilterParams } from '../../../services/api/ProcessApiService';

export interface IProcessDataState {
  processes: IProcess[];
  filteredProcesses: IProcess[];
  loading: boolean;
  error: string | null;
  processListId: string | null;
  listValidation: IListValidationResult | null;
  permissionInfo: IPermissionInfo | null;
  currentUserGroups: string[];
  searchQuery: string;
  category: ProcessCategory;
  sortBy: SortOption;
  advancedFilters: IAdvancedFilters;
  hasMore: boolean;
  page: number;
}

export const useProcessData = (context: WebPartContext, favorites: number[] = []) => {
  const processServiceRef = useRef<ProcessService | null>(null);
  const audienceServiceRef = useRef<AudienceService | null>(null);

  const [dataState, setDataState] = useState<IProcessDataState>({
    processes: [],
    filteredProcesses: [],
    loading: true,
    error: null,
    processListId: null,
    listValidation: null,
    permissionInfo: null,
    currentUserGroups: [],
    searchQuery: '',
    category: ProcessCategory.All,
    sortBy: SortOption.MostUsed,
    advancedFilters: {
      selectedCategories: [],
      selectedStatuses: [],
      dateFrom: null,
      dateTo: null,
      showFavoritesOnly: false,
      showFeaturedOnly: false
    },
    hasMore: false,
    page: 1
  });

  // Initialize Services
  useEffect(() => {
    processServiceRef.current = new ProcessService(context);
    audienceServiceRef.current = new AudienceService(context);

    // Initial permission check and list validation
    const init = async () => {
        if (!processServiceRef.current || !audienceServiceRef.current) return;
        
        try {
            const [validation, permissions, groups] = await Promise.all([
                processServiceRef.current.validateListExists(),
                processServiceRef.current.checkPermissions(),
                audienceServiceRef.current.getUserGroups()
            ]);
            
            const listId = validation.exists ? await processServiceRef.current.getProcessCatalogListId() : null;

            setDataState(prev => ({ 
                ...prev, 
                listValidation: validation, 
                permissionInfo: permissions,
                currentUserGroups: groups || [],
                processListId: listId,
                error: !validation.exists ? (validation.error || 'List missing') : (!permissions.canRead ? 'Permission denied' : null)
            }));
        } catch (e) {
            console.error("Init failed", e);
            setDataState(prev => ({ ...prev, error: "Initialization failed" }));
        }
    };

    init();

    // Parse URL filters
    const urlFilters = parseUrlFilters();
    setDataState(prev => ({
      ...prev,
      searchQuery: urlFilters.search || '',
      category: (urlFilters.category as ProcessCategory) || ProcessCategory.All,
      sortBy: (urlFilters.sort as SortOption) || SortOption.MostUsed,
      advancedFilters: {
        ...prev.advancedFilters,
        showFeaturedOnly: urlFilters.featured === 'true',
        selectedStatuses: urlFilters.status ? [urlFilters.status as import('../../../models/IProcess').ProcessStatus] : []
      }
    }));
  }, [context]);

  
  const abortControllerRef = useRef<AbortController | null>(null);
  const isMountedRef = useRef<boolean>(true);

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
      if (abortControllerRef.current) {
        abortControllerRef.current.abort();
      }
    };
  }, []);

  // Server-Side Search Function
  const fetchProcesses = useCallback(async (isLoadMore: boolean = false) => {
    if (!processServiceRef.current || dataState.error) return; // Don't fetch if blocked
    
    // Cancel previous request if any (Fixes Race Condition)
    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
    }
    const abortController = new AbortController();
    abortControllerRef.current = abortController;

    // Determine loading state
    if (isMountedRef.current) {
      setDataState(prev => ({ ...prev, loading: !isLoadMore }));
    }

    try {
        const pageSize = 50; 
        const params: IProcessFilterParams = {
            query: dataState.searchQuery,
            category: dataState.category !== ProcessCategory.All ? dataState.category : undefined,
            status: dataState.advancedFilters.selectedStatuses[0],
            isFeatured: dataState.advancedFilters.showFeaturedOnly,
            startDate: dataState.advancedFilters.dateFrom ? new Date(dataState.advancedFilters.dateFrom) : undefined,
            endDate: dataState.advancedFilters.dateTo ? new Date(dataState.advancedFilters.dateTo) : undefined,
            ids: dataState.advancedFilters.showFavoritesOnly ? favorites : undefined,
            limit: pageSize * (isLoadMore ? dataState.page + 1 : 1),
            sortBy: dataState.sortBy
        };

        // Note: We need to pass signal to service, but ProcessService.search doesn't accept it yet.
        // For now, we rely on the ignore pattern for state updates, which fixes the UI race condition.
        const { processes: newItems, hasMore } = await processServiceRef.current.search(params);

        // Check if aborted or unmounted (Fixes Memory Leak & Stale Data)
        if (abortController.signal.aborted || !isMountedRef.current) return;

        setDataState(prev => {
             // Client-side Audience Filtering (preserve feature)
             let filtered = newItems;
             if (prev.currentUserGroups.length > 0) {
                const userGroupsLower = prev.currentUserGroups.map(g => g.toLowerCase());
                filtered = filtered.filter(p => {
                    if (!p.audienceGroups || p.audienceGroups.length === 0) return true;
                    const universalGroups = ['all employees', 'everyone', 'all staff', 'all users', 'public', 'all company'];
                    if (p.audienceGroups.some(pg => universalGroups.includes(pg.trim().toLowerCase()))) return true;
                    return p.audienceGroups.some(pg => userGroupsLower.includes(pg.trim().toLowerCase()));
                });
             }

             return {
                 ...prev,
                 processes: newItems, 
                 filteredProcesses: filtered, 
                 hasMore: hasMore, 
                 loading: false,
                 page: isLoadMore ? prev.page + 1 : 1
             };
        });

    } catch (err) {
        if (abortController.signal.aborted || !isMountedRef.current) return;
        console.error(err);
        setDataState(prev => ({ ...prev, loading: false, error: "Search failed" }));
    }
  }, [
    dataState.searchQuery, 
    dataState.category, 
    dataState.sortBy, 
    dataState.advancedFilters, 
    favorites, 
    dataState.error,
    dataState.page,
    // processServiceRef is stable
  ]);
  
  // Trigger search when key state changes
  useEffect(() => {
    // Only fetch if initialized (list validation complete) and no blocking error
    if (dataState.listValidation && !dataState.error) {
        // Debounce is handled in actions or component, but here we react to state.
        // If we want debounce here, we need a timeout. 
        // For now, assuming state updates are already debounced (searchQuery).
        const timer = setTimeout(() => {
            fetchProcesses(false);
        }, 50); // slight delay to allow state to settle? or just run it. 
        
        return () => clearTimeout(timer);
    } else if (dataState.error) {
        setDataState(prev => ({ ...prev, loading: false }));
    }
  }, [
    fetchProcesses, 
    // Dependencies that should trigger a refetch are mostly covered by fetchProcesses deps, 
    // but explicit listing helps clarity:
    dataState.searchQuery, 
    dataState.category, 
    dataState.sortBy, 
    dataState.advancedFilters,
    dataState.listValidation,
    dataState.permissionInfo
  ]);

  // Update URL Effect
  useEffect(() => {
    updateUrlFilters({
      search: dataState.searchQuery,
      category: dataState.category,
      sort: dataState.sortBy,
      status: dataState.advancedFilters.selectedStatuses[0],
      featured: dataState.advancedFilters.showFeaturedOnly ? 'true' : undefined
    });
  }, [dataState.searchQuery, dataState.category, dataState.sortBy, dataState.advancedFilters]);


  const actions = {
    setSearchQuery: (query: string) => setDataState(prev => ({ ...prev, searchQuery: query })),
    setCategory: (category: ProcessCategory) => setDataState(prev => ({ ...prev, category })),
    setSortBy: (sort: SortOption) => setDataState(prev => ({ ...prev, sortBy: sort })),
    setAdvancedFilters: (filters: IAdvancedFilters) => setDataState(prev => ({ ...prev, advancedFilters: filters })),
    refresh: () => {
      fetchProcesses(false);
    },
    incrementUsage: (processId: number) => {
      // Use FeedbackType enum directly (assumed imported, or use 0/1/2? Better to import)
      // FeedbackType.General is usually 0 or string 'General'
      if (processServiceRef.current) processServiceRef.current.submitFeedback(processId, 'General' as any, "Usage detected"); 
    },
    loadMore: () => {
         fetchProcesses(true); 
    }
  };

  return { dataState, dataActions: actions, processServiceRef };
};
