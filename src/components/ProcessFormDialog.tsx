import * as React from 'react';
import {
  Dialog,
  DialogType,
  DialogFooter,
  PrimaryButton,
  DefaultButton,
  TextField,
  Dropdown,
  IDropdownOption,
  Toggle,
  Stack,
  Pivot,
  PivotItem,
  Label,
  Spinner,
  SpinnerSize,
  MessageBar,
  MessageBarType,
  Icon,
  Text,
  IconButton,
  ComboBox,
  IComboBoxOption,
  mergeStyleSets,
  getTheme,
  IStackTokens
} from '@fluentui/react';
import { IProcess } from '../models/IProcess';
import { IProcessFormData } from '../services/api/ProcessApiService';
import { ProcessService } from '../services/ProcessService';
import * as strings from 'ProcessFinderWebPartStrings';

const theme = getTheme();

const styles = mergeStyleSets({
  dialogContainer: {
    selectors: {
      '.ms-Dialog-main': {
        maxWidth: '720px !important',
        minWidth: '560px',
        maxHeight: '90vh',
      }
    }
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    paddingBottom: '16px',
    borderBottom: `1px solid ${theme.palette.neutralLight}`,
    marginBottom: '20px'
  },
  headerIcon: {
    width: 48,
    height: 48,
    borderRadius: '8px',
    backgroundColor: theme.palette.themeLighter,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    color: theme.palette.themePrimary,
    fontSize: 24
  },
  headerText: {
    flex: 1
  },
  headerTitle: {
    fontSize: '20px',
    fontWeight: 600,
    color: theme.palette.neutralPrimary,
    margin: 0
  },
  headerSubtitle: {
    fontSize: '14px',
    color: theme.palette.neutralSecondary,
    margin: 0
  },
  tabContent: {
    minHeight: '360px',
    paddingTop: '16px'
  },
  fieldGroup: {
    marginBottom: '20px'
  },
  fieldDescription: {
    fontSize: '12px',
    color: theme.palette.neutralSecondary,
    marginTop: '4px'
  },
  footer: {
    borderTop: `1px solid ${theme.palette.neutralLight}`,
    paddingTop: '16px',
    marginTop: '16px'
  },
  actionCard: {
    padding: '16px',
    border: `1px solid ${theme.palette.neutralLight}`,
    borderRadius: '8px',
    backgroundColor: theme.palette.neutralLighterAlt
  },
  stepItem: {
    display: 'flex',
    alignItems: 'flex-start',
    gap: '12px',
    padding: '16px',
    border: `1px solid ${theme.palette.neutralLight}`,
    borderRadius: '8px',
    backgroundColor: theme.palette.white,
    marginBottom: '12px'
  },
  stepNumber: {
    width: 32,
    height: 32,
    borderRadius: '50%',
    backgroundColor: theme.palette.themePrimary,
    color: theme.palette.white,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    fontWeight: 600,
    fontSize: 14,
    flexShrink: 0
  },
  stepContent: {
    flex: 1
  },
  stepActions: {
    display: 'flex',
    gap: '4px',
    flexShrink: 0
  },
  addStepButton: {
    marginTop: '12px'
  },
  emptySteps: {
    padding: '32px',
    textAlign: 'center' as const,
    color: theme.palette.neutralSecondary
  },
  hierarchySection: {
    marginBottom: '20px'
  },
  linkedProcessBadge: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px',
    padding: '4px 8px',
    backgroundColor: theme.palette.themeLighter,
    borderRadius: '4px',
    fontSize: '12px',
    color: theme.palette.themePrimary,
    marginTop: '8px'
  }
});

interface IFormStep {
  id: string;
  stepNumber: number;
  title: string;
  hint: string;
  linkedProcessId?: number; // Optional link to a child process
}

export interface IProcessFormDialogProps {
  isOpen: boolean;
  onDismiss: () => void;
  onSave: (data: IProcessFormData) => Promise<void>;
  process?: IProcess | null;
  allProcesses: IProcess[]; // For parent/child selection
  processService?: ProcessService; // Added service prop
  changelogMode?: 'custom' | 'versionHistory';
}

const categoryOptions: IComboBoxOption[] = [
  { key: 'HR', text: 'HR' },
  { key: 'IT', text: 'IT' },
  { key: 'Finance', text: 'Finance' },
  { key: 'Legal', text: 'Legal' },
  { key: 'Operations', text: 'Operations' }
];

const statusOptions: IDropdownOption[] = [
  { key: 'Draft', text: 'Draft', data: { color: '#6B7280' } },
  { key: 'Pending', text: 'Pending Approval', data: { color: '#F59E0B' } },
  { key: 'Approved', text: 'Approved', data: { color: '#10B981' } },
  { key: 'Deprecated', text: 'Deprecated', data: { color: '#EF4444' } }
];

const stackTokens: IStackTokens = { childrenGap: 16 };

export const ProcessFormDialog: React.FC<IProcessFormDialogProps> = ({
  isOpen,
  onDismiss,
  onSave,
  process,
  allProcesses = [],
  processService,
  changelogMode = 'custom'
}) => {
  const isEditing = !!process;

  const [title, setTitle] = React.useState('');
  const [category, setCategory] = React.useState<string>('HR');
  const [summary, setSummary] = React.useState('');
  const [status, setStatus] = React.useState<string>('Draft');
  const [keywords, setKeywords] = React.useState('');
  const [isFeatured, setIsFeatured] = React.useState(false);
  const [primaryActionUrl, setPrimaryActionUrl] = React.useState('');
  const [primaryActionLabel, setPrimaryActionLabel] = React.useState('');
  const [selectedTab, setSelectedTab] = React.useState('details');
  
  const [steps, setSteps] = React.useState<IFormStep[]>([]);
  
  const [parentProcessId, setParentProcessId] = React.useState<number | undefined>(undefined);
  const [childProcessIds, setChildProcessIds] = React.useState<number[]>([]);

  const [flowUrl, setFlowUrl] = React.useState('');
  const [agentUrl, setAgentUrl] = React.useState('');

  const [isSaving, setIsSaving] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const [validationErrors, setValidationErrors] = React.useState<Record<string, string>>({});
  const [changelog, setChangelog] = React.useState('');
  const [isAddingCategory, setIsAddingCategory] = React.useState(false);
  const [newCategoryName, setNewCategoryName] = React.useState('');

  const [dynamicCategories, setDynamicCategories] = React.useState<IDropdownOption[]>(
    categoryOptions.map(c => ({ key: c.key, text: c.text }))
  );

  // Get process options for dropdowns (exclude current process)
  const processOptions: IComboBoxOption[] = React.useMemo(() => {
    return allProcesses
      .filter(p => !process || p.id !== process.id)
      .map(p => ({
        key: p.id,
        text: p.title
      }));
  }, [allProcesses, process]);

  // Populate form when editing
  React.useEffect(() => {
    if (process) {
      setTitle(process.title || '');
      setCategory(process.category || 'HR');
      setSummary(process.summary || '');
      setStatus(process.status || 'Draft');
      setKeywords(process.keywords?.join(', ') || '');
      setIsFeatured(process.isFeatured || false);
      setPrimaryActionUrl(process.primaryAction?.url || '');
      setPrimaryActionLabel(process.primaryAction?.label || '');
      setFlowUrl(process.flowUrl || '');
      setAgentUrl(process.agentUrl || '');
      
      if (process.steps && process.steps.length > 0) {
        setSteps(process.steps.map((s, i) => ({
          id: `step-${i}`,
          stepNumber: s.stepNumber || i + 1,
          title: s.stepTitle || '',
          hint: s.stepHint || '',
          linkedProcessId: undefined
        })));
      } else if (processService) {
        processService.getProcessSteps(process.id).then(fetchedSteps => {
          if (fetchedSteps && fetchedSteps.length > 0) {
             setSteps(fetchedSteps.map((s, i) => ({
              id: `step-${i}`,
              stepNumber: s.stepNumber || i + 1,
              title: s.stepTitle || '',
              hint: s.stepHint || '',
              linkedProcessId: undefined
            })));
          } else {
             setSteps([]);
          }
        }).catch(err => {
          console.error('Error fetching steps for edit dialog:', err);
          setSteps([]);
        });
      } else {
        setSteps([]);
      }
      
      setParentProcessId(process.parentId);
      setChildProcessIds(process.subProcesses?.map(c => c.id) || []);
    } else {
      setTitle('');
      setCategory('HR');
      setSummary('');
      setStatus('Draft');
      setKeywords('');
      setIsFeatured(false);
      setPrimaryActionUrl('');
      setPrimaryActionLabel('');
      setFlowUrl('');
      setAgentUrl('');
      setSteps([]);
      setParentProcessId(undefined);
      setChildProcessIds([]);
    }
    setError(null);
    setValidationErrors({});
    setSelectedTab('details');
  }, [process, isOpen]);

  const validateForm = (): boolean => {
    const errors: Record<string, string> = {};

    if (!title.trim()) {
      errors.title = 'Title is required';
    } else if (title.length > 255) {
      errors.title = 'Title must be less than 255 characters';
    }

    if (!summary.trim()) {
      errors.summary = 'Summary is required';
    }

    if (primaryActionUrl && !isValidUrl(primaryActionUrl)) {
      errors.primaryActionUrl = 'Please enter a valid URL (http:// or https://)';
    }

    if (flowUrl && !isValidUrl(flowUrl)) {
      errors.flowUrl = 'Please enter a valid URL (http:// or https://)';
    }

    if (agentUrl && !isValidUrl(agentUrl)) {
      errors.agentUrl = 'Please enter a valid URL (http:// or https://)';
    }

    steps.forEach((step, index) => {
      if (!step.title.trim()) {
        errors[`step-${index}-title`] = 'Step title is required';
      }
      if (process && step.linkedProcessId === process.id) {
          errors[`step-${index}-link`] = 'Cannot link to the process itself (circular reference)';
      }
    });

    setValidationErrors(errors);
    return Object.keys(errors).length === 0;
  };

  const isValidUrl = (urlString: string): boolean => {
    try {
      const url = new URL(urlString);
      return url.protocol === 'http:' || url.protocol === 'https:';
    } catch {
      return false;
    }
  };

  const handleSave = async (): Promise<void> => {
    if (!validateForm()) {
      // Navigate to the tab with errors
      if (validationErrors.title || validationErrors.summary) {
        setSelectedTab('details');
      } else if (Object.keys(validationErrors).some(k => k.startsWith('step'))) {
        setSelectedTab('steps');
      }
      return;
    }

    setIsSaving(true);
    setError(null);

    try {
      const formData: IProcessFormData = {
        title: title.trim(),
        category,
        summary: summary.trim(),
        status,
        keywords: keywords.trim(),
        isFeatured,
        primaryActionUrl: primaryActionUrl.trim() || undefined,
        primaryActionLabel: primaryActionLabel.trim() || undefined,
        parentProcessId,
        childProcessIds: childProcessIds.length > 0 ? childProcessIds : undefined,
        // Include changelog if editing
        changelog: isEditing && changelog.trim() ? changelog.trim() : undefined,
        // Automation triggers
        flowUrl: flowUrl.trim() || undefined,
        agentUrl: agentUrl.trim() || undefined,
        // Include steps with linked process info
        steps: steps.map((s, i) => ({
          stepNumber: i + 1,
          title: s.title.trim(),
          hint: s.hint.trim(),
          linkedProcessId: s.linkedProcessId
        }))
      };

      await onSave(formData);
      onDismiss();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save process');
    } finally {
      setIsSaving(false);
    }
  };

  const addStep = (): void => {
    const newStep: IFormStep = {
      id: `step-${Date.now()}`,
      stepNumber: steps.length + 1,
      title: '',
      hint: '',
      linkedProcessId: undefined
    };
    setSteps([...steps, newStep]);
  };

  const updateStep = (id: string, field: keyof IFormStep, value: string | number | undefined): void => {
    setSteps(steps.map(s => s.id === id ? { ...s, [field]: value } : s));
  };

  const removeStep = (id: string): void => {
    setSteps(steps.filter(s => s.id !== id).map((s, i) => ({ ...s, stepNumber: i + 1 })));
  };

  const moveStep = (id: string, direction: 'up' | 'down'): void => {
    const index = steps.findIndex(s => s.id === id);
    if (direction === 'up' && index > 0) {
      const newSteps = [...steps];
      [newSteps[index - 1], newSteps[index]] = [newSteps[index], newSteps[index - 1]];
      setSteps(newSteps.map((s, i) => ({ ...s, stepNumber: i + 1 })));
    } else if (direction === 'down' && index < steps.length - 1) {
      const newSteps = [...steps];
      [newSteps[index], newSteps[index + 1]] = [newSteps[index + 1], newSteps[index]];
      setSteps(newSteps.map((s, i) => ({ ...s, stepNumber: i + 1 })));
    }
  };

  const addChildProcess = (processId: number): void => {
    if (!childProcessIds.includes(processId)) {
      setChildProcessIds([...childProcessIds, processId]);
    }
  };

  const removeChildProcess = (processId: number): void => {
    setChildProcessIds(childProcessIds.filter(id => id !== processId));
  };

  const getProcessTitle = (processId: number): string => {
    const p = allProcesses.find(proc => proc.id === processId);
    return p?.title || `Process #${processId}`;
  };

  const dialogContentProps = {
    type: DialogType.close,
    showCloseButton: true
  };

  const modalProps = {
    isBlocking: true,
    className: styles.dialogContainer
  };

  const renderHeader = (): JSX.Element => (
    <div className={styles.header}>
      <div className={styles.headerIcon}>
        <Icon iconName={isEditing ? 'Edit' : 'Add'} />
      </div>
      <div className={styles.headerText}>
        <h2 className={styles.headerTitle}>
          {isEditing ? strings.EditProcessTitle : strings.CreateProcessTitle}
        </h2>
        <p className={styles.headerSubtitle}>
          {isEditing 
            ? strings.EditProcessSubtitle.replace('{0}', process?.title || '') 
            : strings.CreateProcessSubtitle}
        </p>
      </div>
    </div>
  );

  const renderDetailsTab = (): JSX.Element => (
    <Stack tokens={stackTokens}>
      <div className={styles.fieldGroup}>
        <TextField
          label={strings.TitleLabel}
          required
          value={title}
          onChange={(_, value) => setTitle(value || '')}
          placeholder={strings.TitlePlaceholder}
          errorMessage={validationErrors.title}
          disabled={isSaving}
          styles={{ root: { width: '100%' } }}
        />
        <Text className={styles.fieldDescription}>
          {strings.TitleDesc}
        </Text>
      </div>

      <Stack horizontal tokens={{ childrenGap: 16 }}>
        <Stack.Item grow={1}>
          {isAddingCategory ? (
            <Stack tokens={{ childrenGap: 8 }}>
              <TextField
                label={strings.NewCategoryName}
                required
                value={newCategoryName}
                onChange={(_, value) => setNewCategoryName(value || '')}
                placeholder={strings.NewCategoryName}
                disabled={isSaving}
              />
              <Stack horizontal tokens={{ childrenGap: 8 }}>
                <PrimaryButton
                  text={strings.Add}
                  disabled={!newCategoryName.trim()}
                  onClick={() => {
                    const trimmed = newCategoryName.trim();
                    if (trimmed && !dynamicCategories.some(c => c.key === trimmed)) {
                      setDynamicCategories([...dynamicCategories, { key: trimmed, text: trimmed }]);
                    }
                    setCategory(trimmed);
                    setNewCategoryName('');
                    setIsAddingCategory(false);
                  }}
                />
                <DefaultButton
                  text="Cancel"
                  onClick={() => {
                    setNewCategoryName('');
                    setIsAddingCategory(false);
                  }}
                />
              </Stack>
            </Stack>
          ) : (
            <Dropdown
              label={strings.CategoryFilterLabel}
              required
              options={[
                ...dynamicCategories,
                { key: 'divider', text: '-', itemType: 1 }, // Divider
                { key: '__add_new__', text: '+ ' + strings.Add + '...' }
              ]}
              selectedKey={category}
              onChange={(_, option) => {
                if (option?.key === '__add_new__') {
                  setIsAddingCategory(true);
                } else if (option) {
                  setCategory(option.key as string);
                }
              }}
              disabled={isSaving}
            />
          )}
        </Stack.Item>
        <Stack.Item grow={1}>
          <Dropdown
            label={strings.Status}
            options={statusOptions}
            selectedKey={status}
            onChange={(_, option) => option && setStatus(option.key as string)}
            disabled={isSaving}
          />
        </Stack.Item>
      </Stack>

      <div className={styles.fieldGroup}>
        <TextField
          label={strings.SummaryLabel}
          required
          multiline
          rows={4}
          value={summary}
          onChange={(_, value) => setSummary(value || '')}
          placeholder={strings.SummaryPlaceholder}
          errorMessage={validationErrors.summary}
          disabled={isSaving}
          styles={{ root: { width: '100%' } }}
        />
      </div>

      <div className={styles.fieldGroup}>
        <TextField
          label={strings.KeywordsLabel}
          value={keywords}
          onChange={(_, value) => setKeywords(value || '')}
          placeholder={strings.KeywordsPlaceholder}
          disabled={isSaving}
          styles={{ root: { width: '100%' } }}
        />
        <Text className={styles.fieldDescription}>
          {strings.KeywordsDesc}
        </Text>
      </div>

      {isEditing && (
        <div className={styles.fieldGroup}>
          <TextField
            label={changelogMode === 'versionHistory' ? strings.VersionCommentLabel : strings.ChangelogLabel}
            multiline
            rows={2}
            value={changelog}
            onChange={(_, value) => setChangelog(value || '')}
            placeholder={strings.ChangelogPlaceholder}
            disabled={isSaving}
            styles={{ root: { width: '100%' } }}
          />
          <Text className={styles.fieldDescription}>
            {changelogMode === 'versionHistory' 
              ? 'This will be viewable in SharePoint version history'
              : 'This will be recorded in the process ChangeLog field'}
          </Text>
        </div>
      )}
    </Stack>
  );

  const renderStepsTab = (): JSX.Element => (
    <Stack tokens={stackTokens}>
      <Text>
        Add step-by-step instructions to guide users through this process.
        You can optionally link steps to child processes for complex workflows.
      </Text>

      {steps.length === 0 ? (
        <div className={styles.emptySteps}>
          <Icon iconName="NumberedList" styles={{ root: { fontSize: 48, marginBottom: 16 } }} />
          <Text block>{strings.NoSteps}</Text>
          <Text variant="small">Click "{strings.AddStep}" to create your first step</Text>
        </div>
      ) : (
        steps.map((step, index) => (
          <div key={step.id} className={styles.stepItem}>
            <div className={styles.stepNumber}>{index + 1}</div>
            <div className={styles.stepContent}>
              <TextField
                placeholder={strings.StepTitle}
                value={step.title}
                onChange={(_, value) => updateStep(step.id, 'title', value || '')}
                errorMessage={validationErrors[`step-${index}-title`]}
                disabled={isSaving}
                styles={{ root: { marginBottom: 8 } }}
              />
              <TextField
                placeholder={strings.StepHint}
                value={step.hint}
                onChange={(_, value) => updateStep(step.id, 'hint', value || '')}
                disabled={isSaving}
                multiline
                rows={2}
                styles={{ root: { marginBottom: 8 } }}
              />
              <ComboBox
                label={strings.LinkToChild}
                placeholder={strings.SelectProcess}
                options={processOptions}
                selectedKey={step.linkedProcessId}
                onChange={(_, option) => updateStep(step.id, 'linkedProcessId', option?.key as number | undefined)}
                disabled={isSaving}
                allowFreeform={false}
                autoComplete="on"
                styles={{ root: { marginTop: 8 } }}
              />
              {step.linkedProcessId && (
                <div className={styles.linkedProcessBadge}>
                  <Icon iconName="Link" />
                  <span>Links to: {getProcessTitle(step.linkedProcessId)}</span>
                </div>
              )}
            </div>
            <div className={styles.stepActions}>
              <IconButton
                iconProps={{ iconName: 'Up' }}
                title="Move up"
                disabled={index === 0 || isSaving}
                onClick={() => moveStep(step.id, 'up')}
              />
              <IconButton
                iconProps={{ iconName: 'Down' }}
                title="Move down"
                disabled={index === steps.length - 1 || isSaving}
                onClick={() => moveStep(step.id, 'down')}
              />
              <IconButton
                iconProps={{ iconName: 'Delete' }}
                title="Remove step"
                disabled={isSaving}
                onClick={() => removeStep(step.id)}
                styles={{ root: { color: theme.palette.redDark } }}
              />
            </div>
          </div>
        ))
      )}

      <DefaultButton
        iconProps={{ iconName: 'Add' }}
        text={strings.AddStep}
        onClick={addStep}
        disabled={isSaving}
        className={styles.addStepButton}
      />
    </Stack>
  );

  const renderHierarchyTab = (): JSX.Element => (
    <Stack tokens={stackTokens}>
      <Text>
        Organize this process within your process hierarchy. Set a parent process
        to nest this under, or add child processes to create sub-workflows.
      </Text>

      <div className={styles.hierarchySection}>
        <Label>{strings.ParentProcess}</Label>
        <div className={styles.actionCard}>
          <ComboBox
            placeholder={strings.SelectProcess}
            options={processOptions}
            selectedKey={parentProcessId}
            onChange={(_, option) => setParentProcessId(option?.key as number | undefined)}
            disabled={isSaving}
            allowFreeform={false}
            autoComplete="on"
          />
          <Text className={styles.fieldDescription}>
            If set, this process will appear as a child of the selected parent
          </Text>
        </div>
      </div>

      <div className={styles.hierarchySection}>
        <Label>{strings.SubProcesses}</Label>
        <div className={styles.actionCard}>
          <Stack tokens={{ childrenGap: 8 }}>
            <ComboBox
              placeholder="Add a child process..."
              options={processOptions.filter(o => !childProcessIds.includes(o.key as number))}
              onChange={(_, option) => {
                if (option) {
                  addChildProcess(option.key as number);
                }
              }}
              selectedKey={null}
              disabled={isSaving}
              allowFreeform={false}
              autoComplete="on"
            />
            
            {childProcessIds.length > 0 ? (
              <Stack tokens={{ childrenGap: 4 }}>
                {childProcessIds.map(childId => (
                  <Stack 
                    key={childId} 
                    horizontal 
                    verticalAlign="center" 
                    tokens={{ childrenGap: 8 }}
                    styles={{ root: { 
                      padding: '8px 12px', 
                      backgroundColor: theme.palette.neutralLighter,
                      borderRadius: '4px'
                    }}}
                  >
                    <Icon iconName="FileCode" />
                    <Text styles={{ root: { flex: 1 } }}>{getProcessTitle(childId)}</Text>
                    <IconButton
                      iconProps={{ iconName: 'Cancel' }}
                      title="Remove"
                      onClick={() => removeChildProcess(childId)}
                      disabled={isSaving}
                      styles={{ root: { height: 24, width: 24 } }}
                    />
                  </Stack>
                ))}
              </Stack>
            ) : (
              <Text variant="small" styles={{ root: { color: theme.palette.neutralSecondary, fontStyle: 'italic' } }}>
                No child processes added
              </Text>
            )}
          </Stack>
          <Text className={styles.fieldDescription}>
            Child processes will be shown as sub-items of this process
          </Text>
        </div>
      </div>
    </Stack>
  );

  const renderSettingsTab = (): JSX.Element => (
    <Stack tokens={stackTokens}>
      <div className={styles.actionCard}>
        <Stack tokens={{ childrenGap: 12 }}>
          <Toggle
            label={strings.FeaturedProcessLabel}
            checked={isFeatured}
            onChange={(_, checked) => setIsFeatured(checked || false)}
            onText="Yes - Show at top of list"
            offText="No - Normal visibility"
            disabled={isSaving}
          />
          <Text className={styles.fieldDescription}>
            Featured processes appear prominently to all users
          </Text>
        </Stack>
      </div>

      <Label>{strings.PrimaryAction}</Label>
      <div className={styles.actionCard}>
        <Stack tokens={{ childrenGap: 12 }}>
          <TextField
            label={strings.ActionUrl}
            value={primaryActionUrl}
            onChange={(_, value) => setPrimaryActionUrl(value || '')}
            placeholder="https://example.com/start-process"
            errorMessage={validationErrors.primaryActionUrl}
            disabled={isSaving}
            iconProps={{ iconName: 'Link' }}
          />
          <TextField
            label={strings.ButtonLabel}
            value={primaryActionLabel}
            onChange={(_, value) => setPrimaryActionLabel(value || '')}
            placeholder="Start Process"
            disabled={isSaving}
            iconProps={{ iconName: 'ButtonControl' }}
          />
          <Text className={styles.fieldDescription}>
            Users will see a button to launch this action directly
          </Text>
        </Stack>
      </div>

      <Label>{strings.AutomationTriggers}</Label>
      <div className={styles.actionCard}>
        <Stack tokens={{ childrenGap: 12 }}>
          <TextField
            label={strings.PowerAutomateUrl}
            value={flowUrl}
            onChange={(_, value) => setFlowUrl(value || '')}
            placeholder="https://prod-xx.westeurope.logic.azure.com/..."
            disabled={isSaving}
            iconProps={{ iconName: 'Flow' }}
          />
          <Text className={styles.fieldDescription}>
            HTTP trigger URL for a Power Automate Flow to run when users click "{strings.RunFlow}"
          </Text>
          <TextField
            label={strings.CopilotAgentUrl}
            value={agentUrl}
            onChange={(_, value) => setAgentUrl(value || '')}
            placeholder="https://copilotstudio.microsoft.com/..."
            disabled={isSaving}
            iconProps={{ iconName: 'Robot' }}
          />
          <Text className={styles.fieldDescription}>
            URL to open a Copilot Agent or AI assistant for this process
          </Text>
        </Stack>
      </div>
    </Stack>
  );

  return (
    <Dialog
      hidden={!isOpen}
      onDismiss={onDismiss}
      dialogContentProps={dialogContentProps}
      modalProps={modalProps}
      minWidth={560}
      maxWidth={720}
    >
      {renderHeader()}

      {error && (
        <MessageBar 
          messageBarType={MessageBarType.error} 
          onDismiss={() => setError(null)}
          styles={{ root: { marginBottom: 16 } }}
        >
          {error}
        </MessageBar>
      )}

      <Pivot
        selectedKey={selectedTab}
        onLinkClick={(item) => item && setSelectedTab(item.props.itemKey || 'details')}
        styles={{
          root: { marginBottom: 8 },
          link: { fontSize: 14 },
          linkIsSelected: { fontWeight: 600 }
        }}
      >
        <PivotItem headerText={strings.DetailsTab} itemKey="details" itemIcon="Info">
          <div className={styles.tabContent}>
            {renderDetailsTab()}
          </div>
        </PivotItem>
        <PivotItem 
          headerText={`${strings.StepsTab}${steps.length > 0 ? ` (${steps.length})` : ''}`} 
          itemKey="steps"  
          itemIcon="NumberedList"
        >
          <div className={styles.tabContent}>
            {renderStepsTab()}
          </div>
        </PivotItem>
        <PivotItem headerText={strings.HierarchyTab} itemKey="hierarchy" itemIcon="Org">
          <div className={styles.tabContent}>
            {renderHierarchyTab()}
          </div>
        </PivotItem>
        <PivotItem headerText={strings.SettingsTab} itemKey="settings" itemIcon="Settings">
          <div className={styles.tabContent}>
            {renderSettingsTab()}
          </div>
        </PivotItem>
      </Pivot>

      <DialogFooter className={styles.footer}>
        <Stack horizontal tokens={{ childrenGap: 8 }} horizontalAlign="end">
          <DefaultButton 
            onClick={onDismiss} 
            disabled={isSaving}
            text={strings.Cancel}
          />
          <PrimaryButton
            onClick={handleSave}
            disabled={isSaving}
          >
            {isSaving ? (
              <Stack horizontal tokens={{ childrenGap: 8 }} verticalAlign="center">
                <Spinner size={SpinnerSize.small} />
                <span>{strings.Saving}</span>
              </Stack>
            ) : (
              isEditing ? strings.Save : strings.CreateProcessTitle
            )}
          </PrimaryButton>
        </Stack>
      </DialogFooter>
    </Dialog>
  );
};
