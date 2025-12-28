import * as React from 'react';
import {
  Shimmer,
  ShimmerElementType
} from '@fluentui/react/lib/Shimmer';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Icon } from '@fluentui/react/lib/Icon';
import { Text } from '@fluentui/react/lib/Text';
import { IProcessFinderState, useProcessFinder } from '../hooks/useProcessFinder';
import { ProcessCard } from './ProcessCard';
import { ServiceScope, DisplayMode } from '@microsoft/sp-core-library';
import { ProcessCategory } from '../../../models/IProcess';
import { ErrorBoundary } from '../../../components/ErrorBoundary';
import { CardErrorFallback } from './CardErrorFallback';
import styles from './ProcessList.module.scss';
import * as strings from 'ProcessFinderWebPartStrings';



interface IProcessListProps {
  state: IProcessFinderState;
  actions: ReturnType<typeof useProcessFinder>['actions'];
  serviceScope: ServiceScope;
  enableRecentlyViewed?: boolean;
  enablePinnedProcesses?: boolean;
  maxRecentItems?: number;
  onAddProcess?: () => void;
  displayMode?: DisplayMode;
  hasMore?: boolean;
  onLoadMore?: () => void;
}

export const ProcessList: React.FC<IProcessListProps> = ({ 
  state, 
  actions, 
  serviceScope,
  enablePinnedProcesses = true, 
  enableRecentlyViewed = true, 
  maxRecentItems = 5,
  onAddProcess,
  displayMode,
  hasMore,
  onLoadMore
}) => {
  const getGridStyle = (): React.CSSProperties | undefined => {
    if (state.viewMode !== 'grid') return undefined;

    if (state.gridColumns && state.gridColumns !== 'auto') {
      const colCount = parseInt(state.gridColumns, 10);
      if (!isNaN(colCount) && colCount > 0) {
        return { gridTemplateColumns: `repeat(${colCount}, 1fr)` };
      }
    }
    
    return undefined;
  };

  if (state.loading) {
    return (
      <div className={styles.listPanel}>
        <div style={{ padding: '12px' }}>
          <Shimmer shimmerElements={[
            { type: ShimmerElementType.line, height: 200, width: '100%' },
            { type: ShimmerElementType.gap, height: 20, width: '100%' },
            { type: ShimmerElementType.line, height: 200, width: '100%' }
          ]} />
        </div>
      </div>
    );
  }

  if (state.error) {
    return (
      <div className={styles.listPanel}>
        <MessageBar messageBarType={MessageBarType.error}>
          {state.error}
        </MessageBar>
      </div>
    );
  }
  const pinnedProcesses = state.filteredProcesses.filter(p => state.pinnedProcesses.includes(p.id));
  const regularProcesses = state.filteredProcesses.filter(p => !state.pinnedProcesses.includes(p.id));

  const paginatedProcesses = regularProcesses;

  if (state.filteredProcesses.length === 0) {
    const hasActiveFilters = state.searchQuery.trim() !== '' || 
                            state.category !== ProcessCategory.All || 
                            state.advancedFilters.showFavoritesOnly ||
                            state.advancedFilters.showFeaturedOnly ||
                            state.advancedFilters.selectedCategories.length > 0 ||
                            state.advancedFilters.selectedStatuses.length > 0;

    return (
      <div className={styles.listPanel}>
        <div className={styles.emptySearchState}>
          <Icon iconName="Search" className={styles.emptySearchIcon} role="presentation" aria-hidden="true" />
          <Text className={styles.emptySearchTitle}>
            {hasActiveFilters ? strings.NoProcessesFound : strings.NoProcessesFound}
          </Text>
          <Text className={styles.emptySearchText}>
            {hasActiveFilters 
              ? strings.NoProcessesFoundMessage
              : strings.NoConfiguredProcesses}
          </Text>
          {hasActiveFilters && (
            <DefaultButton 
              onClick={() => {
                actions.setCategory(ProcessCategory.All);
                actions.handleSearchChange({} as any, { value: '' });
                actions.setAdvancedFilters({
                  selectedCategories: [],
                  selectedStatuses: [],
                  dateFrom: null,
                  dateTo: null,
                  showFavoritesOnly: false,
                  showFeaturedOnly: false
                });
              }}
            >
              Clear all filters
            </DefaultButton>
          )}
          {!hasActiveFilters && displayMode === DisplayMode.Edit && onAddProcess && (
             <PrimaryButton 
               iconProps={{ iconName: 'Add' }}
               onClick={onAddProcess}
               styles={{ root: { marginTop: 16 } }}
             >
               Create First Process
             </PrimaryButton>
          )}
        </div>
      </div>
    );
  }

  const recentlyViewedProcesses = enableRecentlyViewed && state.searchQuery.trim() === '' 
    ? state.recentlyViewedProcessIds
        .slice(0, maxRecentItems)
        .map(id => state.processes.find(p => p.id === id))
        .filter((p): p is typeof p & object => p !== undefined)
    : [];

  return (
    <div className={styles.listPanel}>
       {recentlyViewedProcesses.length > 0 && (
         <div className={styles.pinnedSection}>
           <div className={styles.sectionHeader}>
             <Text className={styles.sectionTitle}>Recently Viewed</Text>
             <Text className={styles.sectionCount}>({recentlyViewedProcesses.length})</Text>
           </div>
           <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList} style={getGridStyle()}>
             {recentlyViewedProcesses.map(process => (
               <ErrorBoundary key={`recent-${process.id}`} fallback={<CardErrorFallback />}>
                 <ProcessCard
                   process={process}
                   isSelected={state.selectedProcess?.id === process.id}
                   isFavorite={state.favorites.includes(process.id)}
                   isPinned={state.pinnedProcesses.includes(process.id)}
                   viewMode={state.viewMode}
                   viewDensity={state.viewDensity}
                   searchQuery={state.searchQuery}
                   bulkSelectionMode={state.bulkSelectionMode}
                   isChecked={state.selectedProcessIds.includes(process.id)}
                   onSelect={actions.handleSelectProcess}
                   onToggleFavorite={actions.handleToggleFavorite}
                   onTogglePin={actions.handleTogglePin}
                   onShare={actions.handleShareLink}
                   onCheckboxChange={actions.handleProcessCheckboxChange}
                   serviceScope={serviceScope}
                 />
               </ErrorBoundary>
             ))}
           </div>
         </div>
       )}

       {enablePinnedProcesses && pinnedProcesses.length > 0 && (
         <div className={styles.pinnedSection}>
           <div className={styles.sectionHeader}>
             <Text className={styles.sectionTitle}>Pinned Processes</Text>
             <Text className={styles.sectionCount}>({pinnedProcesses.length})</Text>
           </div>
           <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList} style={getGridStyle()}>
             {pinnedProcesses.map(process => (
               <ErrorBoundary key={`pinned-${process.id}`} fallback={<CardErrorFallback />}>
                 <ProcessCard
                   process={process}
                   isSelected={state.selectedProcess?.id === process.id}
                   isFavorite={state.favorites.includes(process.id)}
                   isPinned={true}
                   viewMode={state.viewMode}
                   viewDensity={state.viewDensity}
                   searchQuery={state.searchQuery}
                   bulkSelectionMode={state.bulkSelectionMode}
                   isChecked={state.selectedProcessIds.includes(process.id)}
                   onSelect={actions.handleSelectProcess}
                   onToggleFavorite={actions.handleToggleFavorite}
                   onTogglePin={actions.handleTogglePin}
                   onShare={actions.handleShareLink}
                   onCheckboxChange={actions.handleProcessCheckboxChange}
                   serviceScope={serviceScope}
                 />
               </ErrorBoundary>
             ))}
           </div>
         </div>
       )}

       <div className={styles.sectionHeader}>
         <Text className={styles.sectionTitle}>All Processes</Text>
         <Text className={styles.sectionCount}>({regularProcesses.length})</Text>
       </div>
       <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList} style={getGridStyle()}>
         {paginatedProcesses.map(process => (
           <ErrorBoundary key={process.id} fallback={<CardErrorFallback />}>
             <ProcessCard
               process={process}
               isSelected={state.selectedProcess?.id === process.id}
               isFavorite={state.favorites.includes(process.id)}
               isPinned={false}
               viewMode={state.viewMode}
               viewDensity={state.viewDensity}
               searchQuery={state.searchQuery}
               bulkSelectionMode={state.bulkSelectionMode}
               isChecked={state.selectedProcessIds.includes(process.id)}
               onSelect={actions.handleSelectProcess}
               onToggleFavorite={actions.handleToggleFavorite}
               onTogglePin={actions.handleTogglePin}
               onShare={actions.handleShareLink}
               onCheckboxChange={actions.handleProcessCheckboxChange}
               serviceScope={serviceScope}
             />
           </ErrorBoundary>
         ))}
       </div>


       {hasMore && onLoadMore && (
         <div style={{ marginTop: '20px', textAlign: 'center', marginBottom: '20px' }}>
            <DefaultButton 
              onClick={onLoadMore}
              iconProps={{ iconName: 'ChevronDown' }}
            >
              Load more processes
            </DefaultButton>
         </div>
       )}
    </div>
  );
};
