import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IProcess } from '../../../models/IProcess';
import { ViewDensity, ViewMode } from '../../../models/IViewSettings';
import { usePreferences, IPreferencesState } from './usePreferences';
import { useProcessData, IProcessDataState } from './useProcessData';
import { useProcessSelection } from './useProcessSelection';

export { ViewDensity, ViewMode };

export interface IRecentSearch {
  query: string;
  timestamp: Date;
}

// Combined state interface for compatibility
export interface IProcessFinderState extends IPreferencesState, IProcessDataState {
  // Selection state
  selectedProcess: IProcess | null;
  bulkSelectionMode: boolean;
  selectedProcessIds: number[];
  isShareDialogOpen: boolean;
  processToShare: IProcess | null;
  
  // UI logic state

  isCommandPaletteOpen: boolean;
  isAdvancedFiltersPanelOpen: boolean;
}

export const useProcessFinder = (context: WebPartContext) => {
  const searchBoxRef = React.useRef<HTMLInputElement>(null);
  
  // UI State

  const [isCommandPaletteOpen, setIsCommandPaletteOpen] = React.useState(false);
  const [isAdvancedFiltersPanelOpen, setIsAdvancedFiltersPanelOpen] = React.useState(false);

  // Sub-hooks
  const { preferences, preferenceActions } = usePreferences(context);
  const { dataState, dataActions, processServiceRef } = useProcessData(context, preferences.favorites);
  
  // Selection hook needs access to dataState for selecting all filtered processes
  const { selectionState, selectionActions } = useProcessSelection(
      context, 
      dataState.processes, 
  );

  // Combined State
  const state: IProcessFinderState = {
    ...preferences,
    ...dataState,
    ...selectionState,

    isCommandPaletteOpen,
    isAdvancedFiltersPanelOpen
  };
  
  // Keyboard Shortcuts
  React.useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent): void => {
      if (e.key === '/' && document.activeElement?.tagName !== 'INPUT') {
        e.preventDefault();
        searchBoxRef.current?.focus();
      }
      if (e.key === 'Escape') {
        if (state.selectedProcess) {
          selectionActions.setSelectedProcess(null);
        } else if (state.searchQuery) {
          dataActions.setSearchQuery('');
        }
      }
      if ((e.ctrlKey || e.metaKey) && e.key === 'k') {
        e.preventDefault();
        setIsCommandPaletteOpen(true);
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [state.selectedProcess, state.searchQuery]);


  // Actions Wrapper
  const actions = {
    // Data Actions
    handleRefresh: () => {
        dataActions.refresh();
        // Toast handled in sub-hook or component?
        // ToastUtils.success('Processes refreshed'); // Moving toast to component level or keeping here? keeping logic here for parity
    },
    handleSearchChange: (_: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>, data?: { value: string }) => {
        if (data) {
          dataActions.setSearchQuery(data.value);
          preferenceActions.addRecentSearch(data.value);
        }
    },
    setCategory: dataActions.setCategory,
    setAdvancedFilters: dataActions.setAdvancedFilters,
    setIsAdvancedFiltersPanelOpen,
    setIsCommandPaletteOpen,

    // Selection Actions
    handleSelectProcess: selectionActions.setSelectedProcess,
    setSelectedProcess: selectionActions.setSelectedProcess,
    toggleBulkSelectionMode: selectionActions.toggleBulkSelectionMode,
    handleProcessCheckboxChange: selectionActions.handleProcessCheckboxChange,
    handleSelectAll: () => selectionActions.handleSelectAll(dataState.filteredProcesses),
    handleDeselectAll: selectionActions.handleDeselectAll,
    handleShareLink: selectionActions.handleShareLink,
    setIsShareDialogOpen: selectionActions.setIsShareDialogOpen,
    setProcessToShare: selectionActions.setProcessToShare,

    // Preference Actions
    handleToggleFavorite: preferenceActions.handleToggleFavorite,
    handleTogglePin: preferenceActions.handleTogglePin,
    handleDensityChange: preferenceActions.handleDensityChange,
    handleViewModeChange: preferenceActions.handleViewModeChange,
    handleGridColumnsChange: preferenceActions.handleGridColumnsChange,
    setShowRecentSearches: preferenceActions.setShowRecentSearches,
    handleRecentSearchClick: (query: string) => {
        dataActions.setSearchQuery(query);
        preferenceActions.setShowRecentSearches(false);
    },

    loadMore: dataActions.loadMore,

    // Bulk Actions (Composed)
    handleBulkAddToFavorites: async () => {
         await preferenceActions.setFavorites([...preferences.favorites, ...selectionState.selectedProcessIds]);
         selectionActions.handleDeselectAll();
         selectionActions.toggleBulkSelectionMode(); // Exit bulk mode
    },
    handleBulkRemoveFromFavorites: async () => {
         const newFavs = preferences.favorites.filter(id => !selectionState.selectedProcessIds.includes(id));
         await preferenceActions.setFavorites(newFavs);
         selectionActions.handleDeselectAll();
         selectionActions.toggleBulkSelectionMode();
    },
    handleBulkPin: async () => {
        await preferenceActions.setPinned([...preferences.pinnedProcesses, ...selectionState.selectedProcessIds]);
        selectionActions.handleDeselectAll();
         selectionActions.toggleBulkSelectionMode();
    },
    handleBulkUnpin: async () => {
        const newPinned = preferences.pinnedProcesses.filter(id => !selectionState.selectedProcessIds.includes(id));
        await preferenceActions.setPinned(newPinned);
        selectionActions.handleDeselectAll();
         selectionActions.toggleBulkSelectionMode();
    },

    // Feedback
    handleSubmitFeedback: async (processId: number, feedbackType: import('../../../models/IProcess').FeedbackType, comments?: string) => {
        if (!processServiceRef.current) return;
        try {
             await processServiceRef.current.submitFeedback(processId, feedbackType, comments);
             // ToastUtils.success('Feedback submitted'); // Toast handled by caller or here
        } catch (error) { console.error(error); }
    }
  };

  return { state, actions, refs: { processServiceRef, searchBoxRef } };
};
