import * as React from 'react';
import {
  Dialog,
  DialogType,
  DialogFooter,
  PrimaryButton,
  DefaultButton,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  Text,
  Stack,
  Icon,
  getTheme,
  mergeStyleSets
} from '@fluentui/react';
import { IProcess } from '../models/IProcess';
import * as strings from 'ProcessFinderWebPartStrings';

const theme = getTheme();

const styles = mergeStyleSets({
  dialogContainer: {
    selectors: {
      '.ms-Dialog-main': {
        maxWidth: '480px',
        minWidth: '400px'
      }
    }
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    marginBottom: '16px'
  },
  warningIcon: {
    width: 48,
    height: 48,
    borderRadius: '50%',
    backgroundColor: theme.semanticColors.errorBackground || '#FDE7E9',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    color: theme.semanticColors.errorText || '#A80000',
    fontSize: 24
  },
  headerText: {
    flex: 1
  },
  title: {
    fontSize: '18px',
    fontWeight: 600,
    color: theme.palette.neutralPrimary,
    margin: 0
  },
  subtitle: {
    fontSize: '14px',
    color: theme.palette.neutralSecondary,
    margin: 0
  },
  processList: {
    marginTop: '16px',
    padding: '12px',
    backgroundColor: theme.palette.neutralLighterAlt,
    borderRadius: '4px',
    border: `1px solid ${theme.palette.neutralLight}`,
    maxHeight: '200px',
    overflowY: 'auto'
  },
  processItem: {
    padding: '8px 0',
    borderBottom: `1px solid ${theme.palette.neutralLight}`,
    selectors: {
      '&:last-child': {
        borderBottom: 'none'
      }
    }
  },
  deleteButton: {
    backgroundColor: theme.palette.red || '#D92D20',
    borderColor: theme.palette.red || '#D92D20',
    selectors: {
      '&:hover': {
        backgroundColor: theme.palette.redDark || '#B42318',
        borderColor: theme.palette.redDark || '#B42318'
      }
    }
  }
});

export interface IDeleteConfirmDialogProps {
  isOpen: boolean;
  process?: IProcess | null;
  processes?: IProcess[];
  onConfirm: () => Promise<void>;
  onCancel: () => void;
}

export const DeleteConfirmDialog: React.FC<IDeleteConfirmDialogProps> = ({
  isOpen,
  process,
  processes = [],
  onConfirm,
  onCancel
}) => {
  const [isDeleting, setIsDeleting] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);

  // Determine if we're deleting single or multiple
  const isMultiDelete = processes.length > 1;
  const deleteCount = isMultiDelete ? processes.length : 1;
  const itemsToDelete = isMultiDelete ? processes : process ? [process] : [];

  // Reset state when dialog opens
  React.useEffect(() => {
    if (isOpen) {
      setIsDeleting(false);
      setError(null);
    }
  }, [isOpen]);

  const handleConfirm = async (): Promise<void> => {
    setIsDeleting(true);
    setError(null);

    try {
      await onConfirm();
    } catch (err) {
      setError(err instanceof Error ? err.message : strings.DeleteFail);
      setIsDeleting(false);
    }
  };

  const dialogContentProps = {
    type: DialogType.close,
    showCloseButton: true
  };

  const modalProps = {
    isBlocking: true,
    className: styles.dialogContainer
  };

  const getTitle = (): string => {
    if (isMultiDelete) {
      return strings.DeleteConfirmTitle;
    }
    return strings.DeleteConfirmTitle;
  };

  const getSubtitle = (): string => {
    if (isMultiDelete) {
      return strings.DeleteConfirmSubtitleMulti.replace('{0}', deleteCount.toString());
    }
    return process ? strings.DeleteConfirmSubtitleSingle.replace('{0}', process.title) : strings.DeleteConfirmSubtitleSingle.replace('"{0}"', 'this item');
  };

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={onCancel}
      dialogContentProps={dialogContentProps}
      modalProps={modalProps}
    >
      <div className={styles.header}>
        <div className={styles.warningIcon}>
          <Icon iconName="Warning" />
        </div>
        <div className={styles.headerText}>
          <h2 className={styles.title}>{getTitle()}</h2>
          <p className={styles.subtitle}>{getSubtitle()}</p>
        </div>
      </div>

      <Text>
        {strings.DeleteConfirmMessage}
      </Text>

      {itemsToDelete.length > 0 && (
        <div className={styles.processList}>
          {itemsToDelete.map((p) => (
            <div key={p.id} className={styles.processItem}>
              <Text styles={{ root: { fontWeight: 600 } }}>{p.title}</Text>
              <Text variant="small" styles={{ root: { color: theme.palette.neutralSecondary } }}>
                {p.category}
              </Text>
            </div>
          ))}
        </div>
      )}

      {error && (
        <MessageBar 
          messageBarType={MessageBarType.error} 
          onDismiss={() => setError(null)}
          styles={{ root: { marginTop: 16 } }}
        >
          {error}
        </MessageBar>
      )}

      <DialogFooter>
        <Stack horizontal tokens={{ childrenGap: 8 }} horizontalAlign="end">
          <DefaultButton onClick={onCancel} disabled={isDeleting}>
            {strings.Cancel}
          </DefaultButton>
          <PrimaryButton
            onClick={handleConfirm}
            disabled={isDeleting}
            className={styles.deleteButton}
          >
            {isDeleting ? (
              <Stack horizontal tokens={{ childrenGap: 8 }} verticalAlign="center">
                <Spinner size={SpinnerSize.small} />
                <span>{strings.Deleting}</span>
              </Stack>
            ) : (
              isMultiDelete ? strings.DeleteProcessCount.replace('{0}', deleteCount.toString()) : strings.DeleteProcess
            )}
          </PrimaryButton>
        </Stack>
      </DialogFooter>
    </Dialog>
  );
};
