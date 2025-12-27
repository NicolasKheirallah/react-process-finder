import * as React from 'react';
import {
  ThemeProvider,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Shimmer,
  ShimmerElementType
} from '@fluentui/react';
import { ShareDialog } from '@pnp/spfx-controls-react/lib/ShareDialog';
import { IProcessFinderProps } from './IProcessFinderProps';
import { ToastProvider } from '../../../utils/ToastUtils';
import { CommandPalette } from '../../../components/CommandPalette';
import { AdvancedFiltersPanel } from '../../../components/AdvancedFiltersPanel';
import { ErrorBoundary } from '../../../components/ErrorBoundary';
import { ProcessDetailPanel } from './ProcessDetailPanel';
import { FilterRibbon } from './FilterRibbon';
import { useProcessFinder } from '../hooks/useProcessFinder';
import { ProcessFinderHeader } from './ProcessFinderHeader';
import { ProcessList } from './ProcessList';
import styles from './ProcessFinder.module.scss';
import { GraphListProvisioningService } from '../../../services/GraphListProvisioningService';

export const ProcessFinder: React.FC<IProcessFinderProps> = (props) => {
  const { state, actions, refs } = useProcessFinder(props.context);
  const [isFixing, setIsFixing] = React.useState(false);
  const [fixMessage, setFixMessage] = React.useState<string | null>(null);

  const handleFixSchema = async () => {
    setIsFixing(true);
    setFixMessage("Updating SharePoint lists...");
    try {
      const service = new GraphListProvisioningService(props.context);
      const result = await service.provisionLists();
      if (result.success) {
        setFixMessage("Schema updated! Reloading...");
        setTimeout(() => actions.handleRefresh(), 1000);
      } else {
        setFixMessage(`Fix failed: ${result.message}`);
      }
    } catch (e) {
      setFixMessage(`Fix failed: ${e.message}`);
    } finally {
      setIsFixing(false);
    }
  };

  const isSchemaError = state.error && (
    state.error.includes("400") || 
    state.error.includes("ParentProcess") || 
    state.error.includes("RelatedProcessLookups")
  );

  // Loading state with shimmer
  if (state.loading) {
    return (
      <ThemeProvider>
        <ToastProvider>
          <div className={styles.root}>
            <div className={styles.skeletonContainer} aria-busy="true" aria-label="Loading processes">
              <Shimmer shimmerElements={[{ type: ShimmerElementType.line, height: 60 }]} />
              <Shimmer shimmerElements={[{ type: ShimmerElementType.line, height: 120 }]} />
              <Shimmer shimmerElements={[{ type: ShimmerElementType.line, height: 120 }]} />
              <Shimmer shimmerElements={[{ type: ShimmerElementType.line, height: 120 }]} />
            </div>
          </div>
        </ToastProvider>
      </ThemeProvider>
    );
  }

  // Error state
  if (state.error) {
    return (
      <ThemeProvider>
        <ToastProvider>
          <div className={styles.root}>
            <MessageBar messageBarType={MessageBarType.error}>
              <strong>Unable to load processes</strong>
              <div className={styles.errorMessage}>
                {state.error}
                {isSchemaError && (
                  <div style={{ marginTop: 10 }}>
                    <strong>Diagnostics:</strong> It seems like the SharePoint list schema is missing required columns.
                  </div>
                )}
                {fixMessage && <div style={{ marginTop: 10, fontWeight: 'bold' }}>{fixMessage}</div>}
              </div>
              <div style={{ display: 'flex', gap: 10, marginTop: 10 }}>
                <PrimaryButton onClick={actions.handleRefresh} disabled={isFixing} className={styles.retryButton}>
                  Try again
                </PrimaryButton>
                {isSchemaError && (
                  <PrimaryButton onClick={handleFixSchema} disabled={isFixing}>
                    {isFixing ? "Fixing..." : "Fix Schema"}
                  </PrimaryButton>
                )}
              </div>
            </MessageBar>
          </div>
        </ToastProvider>
      </ThemeProvider>
    );
  }

  return (
    <ThemeProvider>
      <ErrorBoundary>
        <ToastProvider>
          <div className={styles.root}>
            {/* ARIA live region for announcing filter results */}
            <div 
              className={styles.srOnly} 
              aria-live="polite" 
              aria-atomic="true"
            >
              {state.filteredProcesses.length} processes found
            </div>

            <ProcessFinderHeader 
              state={state} 
              actions={actions}
              searchBoxRef={refs.searchBoxRef}
            />

            <FilterRibbon
              selectedCategory={state.category}
              onSelectCategory={actions.setCategory}
              bulkSelectionMode={state.bulkSelectionMode}
              selectedCount={state.selectedProcessIds.length}
              totalCount={state.processes.length}
              filteredCount={state.filteredProcesses.length}
              onSelectAll={actions.handleSelectAll}
              onDeselectAll={actions.handleDeselectAll}
              onBulkFavorite={actions.handleBulkAddToFavorites}
              onBulkUnfavorite={actions.handleBulkRemoveFromFavorites}
              onBulkPin={actions.handleBulkPin}
              onBulkUnpin={actions.handleBulkUnpin}
            />

            <div id="main-content" className={styles.mainContent}>
              <ProcessList 
                state={state}
                actions={actions}
                serviceScope={props.context.serviceScope}
              />

              <ProcessDetailPanel
                process={state.selectedProcess}
                isFavorite={state.selectedProcess ? state.favorites.includes(state.selectedProcess.id) : false}
                processService={refs.processServiceRef.current}
                onClose={() => actions.setSelectedProcess(null)}
                onToggleFavorite={actions.handleToggleFavorite}
                onShare={actions.handleShareLink}
                serviceScope={props.context.serviceScope}
                allProcesses={state.processes}
                onSelectProcess={actions.handleSelectProcess}
              />
            </div>

            <CommandPalette
              isOpen={state.isCommandPaletteOpen}
              onDismiss={() => actions.setIsCommandPaletteOpen(false)}
              processes={state.processes}
              onSelectProcess={actions.handleSelectProcess}
            />

            <AdvancedFiltersPanel
              isOpen={state.isAdvancedFiltersPanelOpen}
              onDismiss={() => actions.setIsAdvancedFiltersPanelOpen(false)}
              filters={state.advancedFilters}
              onFiltersChange={actions.setAdvancedFilters}
              processCount={state.filteredProcesses.length}
            />

            {/* PnP Share Control */}
            {state.isShareDialogOpen && state.processToShare && state.processListId && (
              <ShareDialog
                 isOpen={state.isShareDialogOpen}
                 onClose={() => { actions.setIsShareDialogOpen(false); actions.setProcessToShare(null); }}
                 options={{
                   siteUrl: props.context.pageContext.web.absoluteUrl,
                   listId: state.processListId,
                   itemId: state.processToShare.id, // Ensure .id maps to Item ID
                   name: state.processToShare.title
                 }}
              />
            )}
          </div>
        </ToastProvider>
      </ErrorBoundary>
    </ThemeProvider>
  );
};