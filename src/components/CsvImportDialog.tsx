import * as React from 'react';
import {
  Dialog,
  DialogType,
  DialogFooter,
  PrimaryButton,
  DefaultButton,
  ProgressIndicator,
  MessageBar,
  MessageBarType,
  DetailsList,
  DetailsListLayoutMode,
  IColumn,
  SelectionMode,
  Link,
  Text,
  Stack
} from '@fluentui/react';
import { parseCsv, generateCsvTemplate, ICsvProcessRow } from '../utils/CsvParser';
import { IProcessFormData } from '../services/api/ProcessApiService';
import * as strings from 'ProcessFinderWebPartStrings';

export interface ICsvImportDialogProps {
  isOpen: boolean;
  onDismiss: () => void;
  onImport: (processes: IProcessFormData[]) => Promise<void>;
}

interface IImportState {
  parsedData: ICsvProcessRow[];
  errors: string[];
  isImporting: boolean;
  importProgress: number;
  importComplete: boolean;
  importResults: { success: number; failed: number };
}

export const CsvImportDialog: React.FC<ICsvImportDialogProps> = ({
  isOpen,
  onDismiss,
  onImport
}) => {
  const [state, setState] = React.useState<IImportState>({
    parsedData: [],
    errors: [],
    isImporting: false,
    importProgress: 0,
    importComplete: false,
    importResults: { success: 0, failed: 0 }
  });

  const fileInputRef = React.useRef<HTMLInputElement>(null);

  const handleFileSelect = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target?.result as string;
      const result = parseCsv(text);
      setState(prev => ({
        ...prev,
        parsedData: result.data,
        errors: result.errors,
        importComplete: false
      }));
    };
    reader.readAsText(file);
  };

  const handleDownloadTemplate = (): void => {
    const csv = generateCsvTemplate();
    const blob = new Blob([csv], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'process-import-template.csv';
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleImport = async (): Promise<void> => {
    setState(prev => ({ ...prev, isImporting: true, importProgress: 0 }));

    const processes: IProcessFormData[] = state.parsedData.map(row => ({
      title: row.title,
      summary: row.summary,
      category: row.category,
      status: row.status || 'Draft',
      primaryActionLabel: row.primaryActionLabel,
      primaryActionType: row.primaryActionType,
      primaryActionUrl: row.primaryActionUrl,
      flowUrl: row.flowUrl,
      agentUrl: row.agentUrl,
      steps: row.steps.map((s, i) => ({
        stepNumber: i + 1,
        title: s.title,
        description: s.description
      }))
    }));

    try {
      let success = 0;
      let failed = 0;

      for (let i = 0; i < processes.length; i++) {
        try {
          await onImport([processes[i]]);
          success++;
        } catch {
          failed++;
        }
        setState(prev => ({
          ...prev,
          importProgress: ((i + 1) / processes.length) * 100
        }));
      }

      setState(prev => ({
        ...prev,
        isImporting: false,
        importComplete: true,
        importResults: { success, failed }
      }));
    } catch (error) {
      setState(prev => ({
        ...prev,
        isImporting: false,
        errors: [...prev.errors, `Import failed: ${error}`]
      }));
    }
  };

  const handleClose = (): void => {
    setState({
      parsedData: [],
      errors: [],
      isImporting: false,
      importProgress: 0,
      importComplete: false,
      importResults: { success: 0, failed: 0 }
    });
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
    onDismiss();
  };

  const columns: IColumn[] = [
    { key: 'title', name: strings.TitleLabel, fieldName: 'title', minWidth: 150, maxWidth: 200 },
    { key: 'category', name: strings.CategoryFilterLabel, fieldName: 'category', minWidth: 80, maxWidth: 100 },
    { key: 'status', name: strings.Status, fieldName: 'status', minWidth: 80, maxWidth: 100 },
    { key: 'steps', name: strings.StepsTab, minWidth: 60, maxWidth: 80, onRender: (item: ICsvProcessRow) => item.steps.length }
  ];

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={handleClose}
      dialogContentProps={{
        type: DialogType.largeHeader,
        title: strings.ImportTitle,
        subText: strings.ImportSubtitle
      }}
      modalProps={{
        isBlocking: state.isImporting,
        styles: { main: { minWidth: 600, maxWidth: 800 } }
      }}
    >
      <Stack tokens={{ childrenGap: 16 }}>
        <Text>
          <Link onClick={handleDownloadTemplate}>{strings.DownloadTemplate}</Link>
        </Text>

        <input
          ref={fileInputRef}
          type="file"
          accept=".csv"
          onChange={handleFileSelect}
          style={{ marginBottom: 16 }}
        />

        {state.errors.length > 0 && (
          <MessageBar messageBarType={MessageBarType.error}>
            <ul style={{ margin: 0, paddingLeft: 16 }}>
              {state.errors.map((err, i) => <li key={i}>{err}</li>)}
            </ul>
          </MessageBar>
        )}

        {state.parsedData.length > 0 && !state.importComplete && (
          <>
            <Text variant="mediumPlus">{strings.ImportPreview.replace('{0}', state.parsedData.length.toString())}</Text>
            <div style={{ maxHeight: 300, overflowY: 'auto' }}>
              <DetailsList
                items={state.parsedData}
                columns={columns}
                layoutMode={DetailsListLayoutMode.fixedColumns}
                selectionMode={SelectionMode.none}
                compact
              />
            </div>
          </>
        )}

        {state.isImporting && (
          <ProgressIndicator
            label={strings.Importing}
            percentComplete={state.importProgress / 100}
          />
        )}

        {state.importComplete && (
          <MessageBar
            messageBarType={state.importResults.failed === 0 ? MessageBarType.success : MessageBarType.warning}
          >
            {strings.ImportComplete.replace('{0}', state.importResults.success.toString()).replace('{1}', state.importResults.failed.toString())}
          </MessageBar>
        )}
      </Stack>

      <DialogFooter>
        <PrimaryButton
          text={strings.Import}
          onClick={handleImport}
          disabled={state.parsedData.length === 0 || state.errors.length > 0 || state.isImporting || state.importComplete}
        />
        <DefaultButton
          text={state.importComplete ? strings.Close : strings.Cancel}
          onClick={handleClose}
          disabled={state.isImporting}
        />
      </DialogFooter>
    </Dialog>
  );
};
