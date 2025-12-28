import * as React from 'react';
import {
  Text,
  SearchBox,
  IconButton,
  PrimaryButton,
  CommandBarButton,
  TooltipHost,
  ContextualMenu,
  IContextualMenuItem
} from '@fluentui/react';
import { ExportUtils } from '../../../utils/ExportUtils';
import { DateUtils } from '../../../utils/DateUtils';
import { ToastUtils } from '../../../utils/ToastUtils';
import { IProcessFinderState, useProcessFinder } from '../hooks/useProcessFinder';
import * as strings from 'ProcessFinderWebPartStrings';
import styles from './ProcessFinderHeader.module.scss';



interface IProcessFinderHeaderProps {
  state: IProcessFinderState;
  actions: ReturnType<typeof useProcessFinder>['actions'];
  searchBoxRef: React.RefObject<HTMLInputElement>;
}

export const ProcessFinderHeader: React.FC<IProcessFinderHeaderProps> = ({ state, actions, searchBoxRef }) => {
  const [viewMenuTarget, setViewMenuTarget] = React.useState<HTMLElement | null>(null);
  const [exportMenuTarget, setExportMenuTarget] = React.useState<HTMLElement | null>(null);

  const viewMenuItems: IContextualMenuItem[] = [
    {
      key: 'grid',
      text: strings.GridView,
      iconProps: { iconName: 'GridViewMedium' },
      canCheck: true,
      checked: state.viewMode === 'grid',
      onClick: () => { void actions.handleViewModeChange('grid'); }
    },
    {
      key: 'list',
      text: strings.ListView,
      iconProps: { iconName: 'List' },
      canCheck: true,
      checked: state.viewMode === 'list',
      onClick: () => { void actions.handleViewModeChange('list'); }
    },
    { key: 'divider1', itemType: 1 }, // Divider
    {
      key: 'densityHeader',
      text: 'Density',
      itemType: 0,
      disabled: true,
      style: { fontWeight: 600 }
    },
    {
      key: 'compact',
      text: strings.Compact,
      canCheck: true,
      checked: state.viewDensity === 'compact',
      onClick: () => { void actions.handleDensityChange('compact'); }
    },
    {
      key: 'comfortable',
      text: strings.Comfortable,
      canCheck: true,
      checked: state.viewDensity === 'comfortable',
      onClick: () => { void actions.handleDensityChange('comfortable'); }
    },
    {
      key: 'cozy',
      text: strings.Cozy,
      canCheck: true,
      checked: state.viewDensity === 'cozy',
      onClick: () => { void actions.handleDensityChange('cozy'); }
    },
    { key: 'divider2', itemType: 1 }, // Divider
    {
      key: 'columnsHeader',
      text: 'Grid Columns',
      itemType: 0,
      disabled: true,
      style: { fontWeight: 600 }
    },
    {
      key: 'columnsAuto',
      text: 'Auto (fill space)',
      canCheck: true,
      checked: state.gridColumns === 'auto',
      onClick: () => { actions.handleGridColumnsChange('auto'); },
      disabled: state.viewMode !== 'grid'
    },
    {
      key: 'columns1',
      text: '1 Column',
      canCheck: true,
      checked: state.gridColumns === '1',
      onClick: () => { actions.handleGridColumnsChange('1'); },
      disabled: state.viewMode !== 'grid'
    },
    {
      key: 'columns2',
      text: '2 Columns',
      canCheck: true,
      checked: state.gridColumns === '2',
      onClick: () => { actions.handleGridColumnsChange('2'); },
      disabled: state.viewMode !== 'grid'
    }
  ];

  const exportMenuItems: IContextualMenuItem[] = [
    {
      key: 'csv',
      text: strings.ExportCSV,
      iconProps: { iconName: 'ExcelDocument' },
      onClick: () => { ExportUtils.exportToCSV(state.filteredProcesses); ToastUtils.success('Exported to CSV'); }
    },
    {
      key: 'json',
      text: strings.ExportJSON,
      iconProps: { iconName: 'FileCode' },
      onClick: () => { ExportUtils.exportToJSON(state.filteredProcesses); ToastUtils.success('Exported to JSON'); }
    },
    {
      key: 'print',
      text: strings.PrintPDF,
      iconProps: { iconName: 'Print' },
      onClick: () => { ExportUtils.printToPDF(state.filteredProcesses); ToastUtils.info('Opening print dialog'); }
    }
  ];

  return (
    <div className={styles.commandBar}>
      <div className={styles.commandBarLeft}>
        <Text className={styles.appTitle}>{strings.AppName}</Text>
        <div className={styles.searchBoxContainer}>
          <SearchBox
            componentRef={searchBoxRef as any}
            placeholder={strings.SearchPlaceholder}
            value={state.searchQuery}
            onChange={(_, newValue) => actions.handleSearchChange({} as any, { value: newValue || '' })}
            onFocus={() => actions.setShowRecentSearches(true)}
            onBlur={() => setTimeout(() => actions.setShowRecentSearches(false), 200)}
          />
          {state.showRecentSearches && state.recentSearches.length > 0 && (
            <div className={styles.recentSearchDropdown}>
              {state.recentSearches.map((search, index) => (
                <div
                  key={index}
                  className={styles.recentSearchItem}
                  onClick={() => actions.handleRecentSearchClick(search.query)}
                >
                  <span className={styles.recentSearchText}>{search.query}</span>
                  <span className={styles.recentSearchTime}>{DateUtils.formatRelative(search.timestamp)}</span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
      <div className={styles.commandBarRight}>

        <TooltipHost content={strings.RefreshLabel}>
          <IconButton
            iconProps={{ iconName: 'Refresh' }}
            onClick={actions.handleRefresh}
          />
        </TooltipHost>
        <TooltipHost content={strings.AdvancedFilters}>
          <CommandBarButton
            iconProps={{ iconName: 'Filter' }}
            text={strings.Filters}
            onClick={() => actions.setIsAdvancedFiltersPanelOpen(true)}
          />
        </TooltipHost>
        
        <CommandBarButton
          iconProps={{ iconName: 'View' }}
          text={strings.View}
          onClick={(e) => setViewMenuTarget(e.currentTarget as HTMLElement)}
          menuIconProps={{ iconName: 'ChevronDown' }}
        />
        <ContextualMenu
          items={viewMenuItems}
          hidden={!viewMenuTarget}
          target={viewMenuTarget}
          onDismiss={() => setViewMenuTarget(null)}
        />

        <CommandBarButton
          iconProps={{ iconName: 'Download' }}
          text={strings.Export}
          onClick={(e) => setExportMenuTarget(e.currentTarget as HTMLElement)}
          menuIconProps={{ iconName: 'ChevronDown' }}
        />
        <ContextualMenu
          items={exportMenuItems}
          hidden={!exportMenuTarget}
          target={exportMenuTarget}
          onDismiss={() => setExportMenuTarget(null)}
        />

        <TooltipHost content={strings.BulkSelectionMode}>
          {state.bulkSelectionMode ? (
            <PrimaryButton
              iconProps={{ iconName: 'CheckMark' }}
              text={strings.Select}
              onClick={actions.toggleBulkSelectionMode}
            />
          ) : (
            <CommandBarButton
              iconProps={{ iconName: 'CheckMark' }}
              text={strings.Select}
              onClick={actions.toggleBulkSelectionMode}
            />
          )}
        </TooltipHost>
      </div>
    </div>
  );
};
