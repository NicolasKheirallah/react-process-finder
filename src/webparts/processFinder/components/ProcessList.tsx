import * as React from 'react';
import { Text, DefaultButton, Icon } from '@fluentui/react';
import { IProcessFinderState, useProcessFinder } from '../hooks/useProcessFinder';
import { ProcessCard } from './ProcessCard';
import { Pagination } from './Pagination';
import { ServiceScope } from '@microsoft/sp-core-library';
import { ProcessCategory } from '../../../models/IProcess';
import { ErrorBoundary, CardErrorFallback } from '../../../components/ErrorBoundary';
import styles from './ProcessList.module.scss';



interface IProcessListProps {
  state: IProcessFinderState;
  actions: ReturnType<typeof useProcessFinder>['actions'];
  serviceScope: ServiceScope;
}

export const ProcessList: React.FC<IProcessListProps> = ({ state, actions, serviceScope }) => {
  const pinnedProcesses = state.filteredProcesses.filter(p => state.pinnedProcesses.includes(p.id));
  const regularProcesses = state.filteredProcesses.filter(p => !state.pinnedProcesses.includes(p.id));

  // Paginate regular processes
  const startIndex = (state.currentPage - 1) * state.pageSize;
  const endIndex = startIndex + state.pageSize;
  const paginatedProcesses = regularProcesses.slice(startIndex, endIndex);

  // Show empty state when no results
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
          <Icon iconName="Search" className={styles.emptySearchIcon} />
          <Text className={styles.emptySearchTitle}>
            {hasActiveFilters ? 'No matching processes found' : 'No processes available'}
          </Text>
          <Text className={styles.emptySearchText}>
            {hasActiveFilters 
              ? 'Try adjusting your search or filter criteria'
              : 'There are no processes configured yet'}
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
        </div>
      </div>
    );
  }

  // Get recently viewed processes (only show when not actively searching)
  const recentlyViewedProcesses = state.searchQuery.trim() === '' 
    ? state.recentlyViewedProcessIds
        .slice(0, 5)
        .map(id => state.processes.find(p => p.id === id))
        .filter((p): p is typeof p & object => p !== undefined)
    : [];

  return (
    <div className={styles.listPanel}>
       {/* Recently Viewed Section - only show when not searching */}
       {recentlyViewedProcesses.length > 0 && (
         <div className={styles.pinnedSection}>
           <div className={styles.sectionHeader}>
             <Text className={styles.sectionTitle}>Recently Viewed</Text>
             <Text className={styles.sectionCount}>({recentlyViewedProcesses.length})</Text>
           </div>
           <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList}>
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

       {pinnedProcesses.length > 0 && (
         <div className={styles.pinnedSection}>
           <div className={styles.sectionHeader}>
             <Text className={styles.sectionTitle}>Pinned Processes</Text>
             <Text className={styles.sectionCount}>({pinnedProcesses.length})</Text>
           </div>
           <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList}>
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
       <div className={state.viewMode === 'grid' ? styles.processGrid : styles.processList}>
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

       {/* Pagination - only show when there are more processes than page size */}
       {regularProcesses.length > state.pageSize && (
         <Pagination
           currentPage={state.currentPage}
           totalItems={regularProcesses.length}
           pageSize={state.pageSize}
           onPageChange={actions.setCurrentPage}
           onPageSizeChange={actions.setPageSize}
         />
       )}
    </div>
  );
};

