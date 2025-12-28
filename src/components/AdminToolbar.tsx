import * as React from 'react';
import {
  CommandBar,
  ICommandBarItemProps,
  MessageBar,
  MessageBarType
} from '@fluentui/react';
import { IProcess } from '../models/IProcess';
import * as strings from 'ProcessFinderWebPartStrings';

export interface IAdminToolbarProps {
  onAddProcess: () => void;
  onEditProcess?: () => void;
  onDeleteProcess?: () => void;
  onRefresh?: () => void;
  onImportCsv?: () => void;
  selectedProcess?: IProcess | null;
  selectedProcessIds?: number[];
  isMultiSelectMode?: boolean;
}

export const AdminToolbar: React.FC<IAdminToolbarProps> = ({
  onAddProcess,
  onEditProcess,
  onDeleteProcess,
  onRefresh,
  onImportCsv,
  selectedProcess,
  selectedProcessIds = [],
  isMultiSelectMode = false
}) => {
  const hasSingleSelection = !!selectedProcess;
  const hasMultiSelection = selectedProcessIds.length > 0;
  const canEdit = hasSingleSelection && !isMultiSelectMode;
  const canDelete = hasSingleSelection || hasMultiSelection;

  const commandBarItems: ICommandBarItemProps[] = [
    {
      key: 'addProcess',
      text: strings.AddProcess,
      iconProps: { iconName: 'Add' },
      onClick: onAddProcess
    }
  ];

  if (onImportCsv) {
    commandBarItems.push({
      key: 'importCsv',
      text: strings.ImportCsv,
      iconProps: { iconName: 'Upload' },
      onClick: onImportCsv
    });
  }

  if (canEdit && onEditProcess) {
    commandBarItems.push({
      key: 'editProcess',
      text: strings.EditProcess,
      iconProps: { iconName: 'Edit' },
      onClick: onEditProcess,
      disabled: !hasSingleSelection
    });
  }

  if (canDelete && onDeleteProcess) {
    const deleteCount = isMultiSelectMode ? selectedProcessIds.length : 1;
    commandBarItems.push({
      key: 'deleteProcess',
      text: deleteCount > 1 ? strings.DeleteProcessCount.replace('{0}', deleteCount.toString()) : strings.DeleteProcess,
      iconProps: { iconName: 'Delete' },
      onClick: onDeleteProcess,
      disabled: !canDelete,
      buttonStyles: {
        root: { color: '#a4262c' },
        rootHovered: { color: '#a4262c' },
        icon: { color: '#a4262c' },
        iconHovered: { color: '#a4262c' }
      }
    });
  }

  const farItems: ICommandBarItemProps[] = onRefresh ? [
    {
      key: 'refresh',
      text: strings.RefreshLabel,
      iconProps: { iconName: 'Refresh' },
      onClick: onRefresh
    }
  ] : [];

  const getSelectionMessage = (): string => {
    if (isMultiSelectMode && selectedProcessIds.length > 0) {
      return strings.ProcessesSelected.replace('{0}', selectedProcessIds.length.toString());
    }
    if (selectedProcess) {
      return strings.ProcessSelected.replace('{0}', selectedProcess.title);
    }
    return strings.EditModeMessage;
  };

  return (
    <div style={{ marginBottom: 8 }}>
      <MessageBar messageBarType={MessageBarType.info} isMultiline={false}>
        <strong>Edit Mode:</strong> {getSelectionMessage()}
      </MessageBar>
      <CommandBar
        items={commandBarItems}
        farItems={farItems}
        styles={{
          root: {
            padding: 0,
            backgroundColor: 'transparent'
          }
        }}
      />
    </div>
  );
};
