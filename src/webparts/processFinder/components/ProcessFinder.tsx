import * as React from 'react';
import {
  ThemeProvider,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Shimmer,
  ShimmerElementType,
  useTheme
} from '@fluentui/react';
import { DisplayMode } from '@microsoft/sp-core-library';
import { ShareDialog } from '@pnp/spfx-controls-react/lib/ShareDialog';
import { IProcessFinderProps } from './IProcessFinderProps';
import * as strings from 'ProcessFinderWebPartStrings';
import { ToastProvider } from '../../../utils/ToastUtils';
import { CommandPalette } from '../../../components/CommandPalette';
import { AdvancedFiltersPanel } from '../../../components/AdvancedFiltersPanel';
import { ErrorBoundary } from '../../../components/ErrorBoundary';
import { AdminToolbar } from '../../../components/AdminToolbar';
import { ProcessFormDialog } from '../../../components/ProcessFormDialog';
import { DeleteConfirmDialog } from '../../../components/DeleteConfirmDialog';
import { CsvImportDialog } from '../../../components/CsvImportDialog';
import { ProcessDetailPanel } from './ProcessDetailPanel';
import { FilterRibbon } from './FilterRibbon';
import { useProcessFinder } from '../hooks/useProcessFinder';
import { ProcessFinderHeader } from './ProcessFinderHeader';
import { ProcessList } from './ProcessList';
import styles from './ProcessFinder.module.scss';
import { GraphListProvisioningService } from '../../../services/GraphListProvisioningService';
import { ProcessApiService, IProcessFormData } from '../../../services/api/ProcessApiService';
import { IProcess } from '../../../models/IProcess';

export const ProcessFinder: React.FC<IProcessFinderProps> = (props) => {
  const { state, actions, refs } = useProcessFinder(props.context);
  const [isFixing, setIsFixing] = React.useState(false);
  const [fixMessage, setFixMessage] = React.useState<string | null>(null);
  const theme = useTheme();

  const [isFormPanelOpen, setIsFormPanelOpen] = React.useState(false);
  const [editingProcess, setEditingProcess] = React.useState<IProcess | undefined>(undefined);
  const [isDeleteDialogOpen, setIsDeleteDialogOpen] = React.useState(false);
  const [processToDelete, setProcessToDelete] = React.useState<IProcess | null>(null);
  const [isCsvImportOpen, setIsCsvImportOpen] = React.useState(false);

  const isEditMode = props.displayMode === DisplayMode.Edit;

  React.useEffect(() => {
    if (props.gridColumns) {
      actions.handleGridColumnsChange(props.gridColumns);
    }
  }, [props.gridColumns]);

  const themeStyles: React.CSSProperties = {
    '--pf-primary-color': props.primaryColor || theme.palette.themePrimary,
    '--pf-background-color': props.backgroundColor || theme.palette.neutralLighterAlt,
    '--pf-card-background': props.cardBackgroundColor || theme.palette.white,
    '--pf-header-text': props.headerTextColor || theme.palette.neutralPrimary,
    '--pf-link-color': props.primaryColor || theme.palette.themePrimary,
    '--pf-border-color': theme.palette.neutralLight,
    '--pf-neutral-secondary': theme.palette.neutralSecondary,
    '--pf-neutral-tertiary': theme.palette.neutralTertiary,
    // Category Colors
    '--pf-category-hr': props.categoryColorHR || '#0078d4',
    '--pf-category-it': props.categoryColorIT || '#107c10',
    '--pf-category-finance': props.categoryColorFinance || '#ffb900',
    '--pf-category-legal': props.categoryColorLegal || '#d13438',
    '--pf-category-operations': props.categoryColorOperations || '#8764b8',
  } as React.CSSProperties;

  const apiServiceRef = React.useRef<ProcessApiService | null>(null);
  if (!apiServiceRef.current) {
    apiServiceRef.current = new ProcessApiService(props.context);
  }

  const handleAddProcess = (): void => {
    setEditingProcess(undefined);
    setIsFormPanelOpen(true);
  };

  const handleEditProcess = (process: IProcess): void => {
    setEditingProcess(process);
    setIsFormPanelOpen(true);
  };

  const handleSaveProcess = async (data: IProcessFormData): Promise<void> => {
    if (!apiServiceRef.current) return;

    let processId: number;

    if (editingProcess) {
      await apiServiceRef.current.updateProcess(
        editingProcess.id, 
        data, 
        props.changelogMode || 'custom'
      );
      processId = editingProcess.id;
      
      // If steps were provided, delete existing and recreate
      if (data.steps && data.steps.length > 0) {
        await apiServiceRef.current.deleteProcessSteps(processId);
        await apiServiceRef.current.createProcessSteps(processId, data.steps);
      }
    } else {
      processId = await apiServiceRef.current.createProcess(data);
      
      // Create steps for new process
      if (data.steps && data.steps.length > 0) {
        await apiServiceRef.current.createProcessSteps(processId, data.steps);
      }
    }
    
    // Refresh list after save
    actions.handleRefresh();
  };

  const handleConfirmDelete = async (): Promise<void> => {
    if (!apiServiceRef.current || !processToDelete) return;

    await apiServiceRef.current.deleteProcess(processToDelete.id);
    setIsDeleteDialogOpen(false);
    setProcessToDelete(null);
    
    // Clear selection if deleted process was selected
    if (state.selectedProcess?.id === processToDelete.id) {
      actions.handleSelectProcess(null as unknown as IProcess);
    }
    
    // Refresh list after delete
    actions.handleRefresh();
  };

  const canDeleteSelected = state.selectedProcess || (state.bulkSelectionMode && state.selectedProcessIds.length > 0);

  const handleDeleteSelected = (): void => {
    if (state.bulkSelectionMode && state.selectedProcessIds.length > 0) {
      // Multi-select delete - for now, delete first selected and show dialog
      const firstId = state.selectedProcessIds[0];
      const process = state.filteredProcesses.find(p => p.id === firstId);
      if (process) {
        setProcessToDelete(process);
        setIsDeleteDialogOpen(true);
      }
    } else if (state.selectedProcess) {
      // Single process delete
      setProcessToDelete(state.selectedProcess);
      setIsDeleteDialogOpen(true);
    }
  };

  const handleFixSchema = async () => {
    setIsFixing(true);
    setFixMessage(strings.StatusUpdatingSchema);
    try {
      const service = new GraphListProvisioningService(props.context);
      const result = await service.provisionLists();
      if (result.success) {
        setFixMessage(strings.StatusSchemaUpdated);
        setTimeout(() => actions.handleRefresh(), 1000);
      } else {
        setFixMessage(strings.StatusSchemaFixFailed.replace('{0}', result.message || ''));
      }
    } catch (e) {
      setFixMessage(strings.StatusSchemaFixFailed.replace('{0}', e.message));
    } finally {
      setIsFixing(false);
    }
  };

  const isSchemaError = state.error && (
    state.error.includes("400") || 
    state.error.includes("ParentProcess") || 
    state.error.includes("RelatedProcessLookups")
  );

  if (state.loading) {
    return (
      <ThemeProvider>
        <ToastProvider>
          <div className={styles.root}>
            <div className={styles.skeletonContainer} aria-busy="true" aria-label={strings.LoadingProcesses}>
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

  if (state.error) {
    return (
      <ThemeProvider>
        <ToastProvider>
          <div className={styles.root}>
            <MessageBar messageBarType={MessageBarType.error}>
              <strong>{strings.ErrorLoadingProcessesTitle}</strong>
              <div className={styles.errorMessage}>
                {state.error}
                {isSchemaError && (
                  <div style={{ marginTop: 10 }}>
                    <strong>{strings.SchemaErrorDiagnostics}</strong>
                  </div>
                )}
                {fixMessage && <div style={{ marginTop: 10, fontWeight: 'bold' }}>{fixMessage}</div>}
              </div>
              <div style={{ display: 'flex', gap: 10, marginTop: 10 }}>
                <PrimaryButton onClick={actions.handleRefresh} disabled={isFixing} className={styles.retryButton}>
                  {strings.Retry}
                </PrimaryButton>
                {isSchemaError && (
                  <PrimaryButton onClick={handleFixSchema} disabled={isFixing}>
                    {isFixing ? strings.FixingSchema : strings.FixSchema}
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
          <div className={styles.root} style={themeStyles}>
            {/* ARIA live region for announcing filter results */}
            <div 
              className={styles.srOnly} 
              aria-live="polite" 
              aria-atomic="true"
            >
              {state.filteredProcesses.length} processes found
            </div>

            {isEditMode && (
              <AdminToolbar
                onAddProcess={handleAddProcess}
                onEditProcess={state.selectedProcess ? () => handleEditProcess(state.selectedProcess!) : undefined}
                onDeleteProcess={canDeleteSelected ? handleDeleteSelected : undefined}
                onRefresh={actions.handleRefresh}
                onImportCsv={() => setIsCsvImportOpen(true)}
                selectedProcess={state.selectedProcess}
                selectedProcessIds={state.selectedProcessIds}
                isMultiSelectMode={state.bulkSelectionMode}
              />
            )}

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

            <div id="main-content" className={state.selectedProcess ? styles.mainContent : styles.mainContentOneColumn}>
              <ProcessList 
                state={state}
                actions={actions}
                serviceScope={props.context.serviceScope}
                enableRecentlyViewed={props.enableRecentlyViewed !== false}
                enablePinnedProcesses={props.enablePinnedProcesses !== false}
                maxRecentItems={props.maxRecentItems || 5}
                onAddProcess={handleAddProcess}
                displayMode={props.displayMode}
                hasMore={state.hasMore}
                onLoadMore={actions.loadMore}
              />

              {state.selectedProcess && (
                <ProcessDetailPanel
                  process={state.selectedProcess}
                  isFavorite={state.selectedProcess ? state.favorites.includes(state.selectedProcess.id) : false}
                  processService={refs.processServiceRef.current}
                  apiService={apiServiceRef.current || undefined}
                  changelogMode={props.changelogMode || 'custom'}
                  onClose={() => actions.setSelectedProcess(null)}
                  onToggleFavorite={actions.handleToggleFavorite}
                  onShare={actions.handleShareLink}
                  serviceScope={props.context.serviceScope}
                  allProcesses={state.processes}
                  onSelectProcess={actions.handleSelectProcess}
                />
              )}
            </div>

            {props.enableCommandPalette !== false && (
              <CommandPalette
                isOpen={state.isCommandPaletteOpen}
                onDismiss={() => actions.setIsCommandPaletteOpen(false)}
                processes={state.processes}
                onSelectProcess={actions.handleSelectProcess}
              />
            )}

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

            {isEditMode && (
              <ProcessFormDialog
                isOpen={isFormPanelOpen}
                onDismiss={() => setIsFormPanelOpen(false)}
                onSave={handleSaveProcess}
                process={editingProcess}
                allProcesses={state.processes}
                processService={refs.processServiceRef.current || undefined}
                changelogMode={props.changelogMode || 'custom'}
              />
            )}

            {isEditMode && (
              <DeleteConfirmDialog
                isOpen={isDeleteDialogOpen}
                process={processToDelete}
                onConfirm={handleConfirmDelete}
                onCancel={() => {
                  setIsDeleteDialogOpen(false);
                  setProcessToDelete(null);
                }}
              />
            )}

            {isEditMode && (
              <CsvImportDialog
                isOpen={isCsvImportOpen}
                onDismiss={() => setIsCsvImportOpen(false)}
                onImport={async (processes) => {
                  for (const p of processes) {
                    await handleSaveProcess(p);
                  }
                  actions.handleRefresh();
                }}
              />
            )}
          </div>
        </ToastProvider>
      </ErrorBoundary>
    </ThemeProvider>
  );
};