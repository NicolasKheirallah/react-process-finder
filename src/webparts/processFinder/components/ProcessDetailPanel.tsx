import * as React from 'react';
import {
  Text,
  DefaultButton,
  PrimaryButton,
  IconButton,
  TooltipHost,
  Spinner,
  SpinnerSize,
  Icon,
  Persona,
  PersonaSize,
  MessageBar,
  MessageBarType
} from '@fluentui/react';
import { LivePersona } from "@pnp/spfx-controls-react/lib/LivePersona";
import { ServiceScope } from '@microsoft/sp-core-library';
import { IProcess, IProcessStep } from '../../../models/IProcess';
import { DateUtils } from '../../../utils/DateUtils';
import { ProcessService } from '../../../services/ProcessService';
import { ProcessApiService, IVersionHistoryEntry } from '../../../services/api/ProcessApiService';
import * as strings from 'ProcessFinderWebPartStrings';
import styles from './ProcessDetailPanel.module.scss';



interface IProcessDetailPanelProps {
  process: IProcess | null;
  isFavorite: boolean;
  processService: ProcessService | null;
  apiService?: ProcessApiService;
  changelogMode?: 'custom' | 'versionHistory';
  onClose: () => void;
  onToggleFavorite: (processId: number, e: React.MouseEvent) => void;
  onShare: (process: IProcess, e: React.MouseEvent) => void;
  serviceScope: ServiceScope;
  allProcesses: IProcess[];
  onSelectProcess: (process: IProcess) => void;
}

export const ProcessDetailPanel: React.FC<IProcessDetailPanelProps> = ({
  process,
  isFavorite,
  processService,
  apiService,
  changelogMode = 'custom',
  onClose,
  onToggleFavorite,
  onShare,
  serviceScope,
  allProcesses,
  onSelectProcess
}) => {
  const [loadingSteps, setLoadingSteps] = React.useState<boolean>(false);
  const [steps, setSteps] = React.useState<IProcessStep[]>([]);
  const [stepError, setStepError] = React.useState<string | null>(null);
  const [versionHistory, setVersionHistory] = React.useState<IVersionHistoryEntry[]>([]);
  const [loadingVersionHistory, setLoadingVersionHistory] = React.useState(false);
  
  const [flowTriggerState, setFlowTriggerState] = React.useState<'idle' | 'loading' | 'success' | 'error'>('idle');
  const [flowMessage, setFlowMessage] = React.useState<string>('');
  
  const panelRef = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    if (process && panelRef.current) {
      const timer = setTimeout(() => {
        panelRef.current?.focus();
      }, 100);
      return () => clearTimeout(timer);
    }
  }, [process]);

  React.useEffect(() => {
    setSteps([]);
    setStepError(null);
    
    if (!process) {
      setLoadingSteps(false);
      return;
    }

    if (!processService) {
      return;
    }

    if (!process.steps || process.steps.length === 0) {
      setLoadingSteps(true);
      processService.getProcessSteps(process.id)
        .then(fetchedSteps => {
          setSteps(fetchedSteps);
          setLoadingSteps(false);
        })
        .catch(err => {
          console.error("Failed to load steps", err);
          setStepError(strings.StepLoadError);
          setLoadingSteps(false);
        });
    } else {
      setSteps(process.steps || []);
    }
  }, [process, processService]);

  React.useEffect(() => {
    if (!process || changelogMode !== 'versionHistory' || !apiService) {
      setVersionHistory([]);
      return;
    }
    
    setLoadingVersionHistory(true);
    apiService.fetchVersionHistory(process.id)
      .then(history => {
        setVersionHistory(history);
        setLoadingVersionHistory(false);
      })
      .catch(err => {
        console.error('Failed to load version history', err);
        setLoadingVersionHistory(false);
      });
  }, [process, changelogMode, apiService]);

  const getActionButtonInfo = (url: string, defaultLabel?: string): { label: string; icon: string } => {
    const lowerUrl = url.toLowerCase();
    
    if (lowerUrl.includes('forms.office.com') || 
        lowerUrl.includes('forms.microsoft.com') ||
        lowerUrl.includes('docs.google.com/forms') ||
        lowerUrl.includes('typeform.com') ||
        lowerUrl.includes('surveymonkey.com')) {
      return { label: strings.ActionFillForm, icon: 'ClipboardList' };
    }
    
    if (lowerUrl.includes('service-now.com') || 
        lowerUrl.includes('servicenow.com') ||
        lowerUrl.includes('/sp?id=sc_cat_item') ||
        lowerUrl.includes('jira') ||
        lowerUrl.includes('zendesk.com')) {
      return { label: strings.ActionCreateTicket, icon: 'Ticket' };
    }
    
    if (lowerUrl.includes('/lists/') || lowerUrl.includes('/_layouts/')) {
      return { label: strings.OpenList, icon: 'BulletedList' };
    }
    
    if (lowerUrl.match(/\.(docx?|xlsx?|pptx?|pdf)$/i) ||
        lowerUrl.includes('sharepoint.com/:w:') ||
        lowerUrl.includes('sharepoint.com/:x:') ||
        lowerUrl.includes('sharepoint.com/:p:')) {
      return { label: strings.OpenDocument, icon: 'Document' };
    }
    
    return { label: defaultLabel || strings.Open, icon: 'OpenInNewTab' };
  };

  if (!process) {
    return (
      <div className={styles.detailPanel}>
        <div className={styles.emptyState}>
          <Icon iconName="BulletedList" className={styles.emptyStateIcon} />
          <Text className={styles.emptyStateTitle}>{strings.SelectProcess}</Text>
          <Text className={styles.emptyStateText}>
            {strings.SelectProcessMessage}
          </Text>
        </div>
      </div>
    );
  }

  const getCategoryBadgeClass = (category: string): string => {
    switch (category) {
      case 'HR': return styles.badgeHR;
      case 'IT': return styles.badgeIT;
      case 'Finance': return styles.badgeFinance;
      case 'Legal': return styles.badgeLegal;
      case 'Operations': return styles.badgeOperations;
      default: return styles.badgeOperations;
    }
  };

  return (
    <div 
      ref={panelRef}
      className={styles.detailPanel}
      tabIndex={-1}
      role="region"
      aria-label={`Process details for ${process.title}`}
    >
      <div className={styles.detailHeader}>
        <div className={styles.detailTitleRow}>
          <Text className={styles.detailTitle}>{process.title}</Text>
          <TooltipHost content={strings.ClosePanel}>
            <IconButton
              iconProps={{ iconName: 'Cancel' }}
              onClick={onClose}
              ariaLabel={strings.AriaClosePanel}
            />
          </TooltipHost>
        </div>

        <div className={styles.detailBadges}>
          <span className={`${styles.badge} ${getCategoryBadgeClass(process.category)}`}>
            {process.category}
          </span>
          {isFavorite && (
            <span className={`${styles.badge} ${styles.badgeFavorite}`}>
              <Icon iconName="FavoriteStarFill" /> {strings.Favorites}
            </span>
          )}
        </div>

        <div className={styles.detailActions}>
          {process.primaryAction && process.primaryAction.url && (() => {
            const actionInfo = getActionButtonInfo(process.primaryAction!.url, process.primaryAction!.label);
            return (
              <PrimaryButton
                iconProps={{ iconName: actionInfo.icon }}
                onClick={() => window.open(process.primaryAction?.url || '', '_blank', 'noopener,noreferrer')}
              >
                {actionInfo.label}
              </PrimaryButton>
            );
          })()}
          {process.flowUrl && (
            <DefaultButton
              iconProps={{ iconName: flowTriggerState === 'loading' ? undefined : 'Flow' }}
              disabled={flowTriggerState === 'loading'}
              onClick={async () => {
                setFlowTriggerState('loading');
                setFlowMessage('');
                try {
                  const response = await fetch(process.flowUrl!, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    mode: 'cors',
                    body: JSON.stringify({ 
                      processId: process.id, 
                      processTitle: process.title,
                      triggeredAt: new Date().toISOString(),
                      triggeredBy: 'ProcessFinder WebPart'
                    })
                  });
                  if (response.ok) {
                    setFlowTriggerState('success');
                    setFlowMessage(strings.FlowTriggeredSuccess);
                  } else {
                    setFlowTriggerState('error');
                    setFlowMessage(strings.FlowStatusError.replace('{0}', response.status.toString()));
                  }
                } catch (err) {
                  console.error('Flow trigger failed:', err);
                  setFlowTriggerState('error');
                  setFlowMessage(strings.FlowTriggeredError);
                }
                // Auto-dismiss success message after 5 seconds
                setTimeout(() => {
                  if (flowTriggerState !== 'error') {
                    setFlowTriggerState('idle');
                    setFlowMessage('');
                  }
                }, 5000);
              }}
            >
              {flowTriggerState === 'loading' ? (
                <Spinner size={SpinnerSize.xSmall} />
              ) : (
                strings.StartProcess
              )}
            </DefaultButton>
          )}
          {process.agentUrl && (
            <DefaultButton
              iconProps={{ iconName: 'Robot' }}
              onClick={() => window.open(process.agentUrl, '_blank', 'noopener,noreferrer')}
            >
              {strings.AskAgent}
            </DefaultButton>
          )}
          <DefaultButton
            iconProps={{ iconName: 'Share' }}
            onClick={(e) => onShare(process, e as any)}
          >
            {strings.Share}
          </DefaultButton>
          <DefaultButton
            iconProps={{ iconName: isFavorite ? 'FavoriteStarFill' : 'FavoriteStar' }}
            onClick={(e) => onToggleFavorite(process.id, e as any)}
          >
            {isFavorite ? strings.Unfavorite : strings.Favorites}
          </DefaultButton>
        </div>
      </div>

      {flowMessage && (
        <MessageBar
          messageBarType={flowTriggerState === 'success' ? MessageBarType.success : MessageBarType.error}
          isMultiline={false}
          onDismiss={() => {
            setFlowMessage('');
            setFlowTriggerState('idle');
          }}
          dismissButtonAriaLabel={strings.Close}
          className={styles.messageBar}
        >
          {flowMessage}
        </MessageBar>
      )}

      <div className={styles.detailBody}>
        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.Description}</Text>
          <Text className={styles.sectionContent}>{process.summary}</Text>
        </div>

        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.Steps}</Text>
          {loadingSteps ? (
            <Spinner size={SpinnerSize.small} label={strings.LoadingSteps} />
          ) : stepError ? (
            <div style={{ color: '#a80000', padding: '8px 0', display: 'flex', alignItems: 'center', gap: '8px' }}>
               <Icon iconName="ErrorBadge" />
               <span>{stepError}</span>
            </div>
          ) : (
            steps.length > 0 ? (
              <div className={styles.stepsList}>
                {steps.map((step) => (
                  <div key={step.stepNumber} className={styles.stepItem}>
                    <div className={styles.stepNumber}>{step.stepNumber}</div>
                    <div className={styles.stepContent}>
                      <Text className={styles.stepTitle}>{step.stepTitle}</Text>
                      {step.stepHint && <Text className={styles.stepHint}>{step.stepHint}</Text>}
                    </div>
                  </div>
                ))}
              </div>
            ) : (
              <Text className={styles.sectionContent}>{strings.NoSteps}</Text>
            )
          )}
        </div>

        {process.parentId && (() => {
          const parentProcess = allProcesses.find(p => p.id === process.parentId);
          return parentProcess ? (
            <div className={styles.detailSection}>
              <Text className={styles.sectionHeading}>{strings.ParentProcess}</Text>
              <Text 
                className={styles.processLink}
                onClick={() => onSelectProcess(parentProcess)}
              >
                {parentProcess.title}
              </Text>
            </div>
          ) : null;
        })()}

        {process.subProcesses && process.subProcesses.length > 0 && (
          <div className={styles.detailSection}>
            <Text className={styles.sectionHeading}>{strings.SubProcesses}</Text>
            <div className={styles.subProcessList}>
              {process.subProcesses.map(sub => (
                <Text 
                  key={sub.id}
                  className={styles.processLink}
                  onClick={() => onSelectProcess(sub)}
                >
                  {sub.title}
                </Text>
              ))}
            </div>
          </div>
        )}

        {(() => {
          if (!process.relatedProcessIds || process.relatedProcessIds.length === 0) return null;
          const relatedProcesses = allProcesses.filter(p => 
            process.relatedProcessIds?.includes(p.id)
          );
          if (relatedProcesses.length === 0) return null;
          
          return (
            <div className={styles.detailSection}>
              <Text className={styles.sectionHeading}>{strings.RelatedProcesses}</Text>
              <div className={styles.subProcessList}>
                {relatedProcesses.map(related => (
                  <Text 
                    key={related.id}
                    className={styles.processLink}
                    onClick={() => onSelectProcess(related)}
                  >
                    {related.title}
                  </Text>
                ))}
              </div>
            </div>
          );
        })()}

        {process.changeLog && (
          <div className={styles.detailSection}>
            <Text className={styles.sectionHeading}>{strings.VersionHistory}</Text>
            <Text className={styles.sectionContent}>{process.changeLog}</Text>
          </div>
        )}

        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.ProcessOwner}</Text>
          <div className={styles.ownerSection}>
            <LivePersona
              upn={process.owner.email}
              serviceScope={serviceScope as any}
              disableHover={!process.owner.email}
              template={
                <Persona
                  text={process.owner.title || process.owner.name}
                  secondaryText={process.owner.email}
                  size={PersonaSize.size40}
                  imageUrl={process.owner.email ? `/_layouts/15/userphoto.aspx?size=L&accountname=${encodeURIComponent(process.owner.email)}` : undefined}
                />
              }
            />
          </div>
        </div>

        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.Information}</Text>
          <div className={styles.metadataList}>
            <div className={styles.metadataRow}>
              <Icon iconName="Calendar" />
              <Text className={styles.sectionContent}>
                {strings.LastReviewed}: {DateUtils.formatFull(process.lastReviewedDate)}
              </Text>
            </div>
            <div className={styles.metadataRow}>
              <Icon iconName="Contact" />
              <Text className={styles.sectionContent}>
                {strings.Created}: {DateUtils.formatFull(process.created)}
              </Text>
            </div>
          </div>
        </div>

        {((changelogMode === 'custom' && process.changeLog) || 
          (changelogMode === 'versionHistory' && (versionHistory.length > 0 || loadingVersionHistory))) && (
          <div className={styles.detailSection}>
            <Text className={styles.sectionHeading}>{strings.ChangeHistory}</Text>
            <div className={styles.changelogContainer}>
              {changelogMode === 'versionHistory' && loadingVersionHistory && (
                <Spinner size={SpinnerSize.small} label={strings.LoadingHistory} />
              )}
              
              {changelogMode === 'versionHistory' && !loadingVersionHistory && versionHistory.map((entry, index) => (
                <div key={index} className={styles.changelogEntry}>
                  <div className={styles.changelogMeta}>
                    <Icon iconName="History" />
                    <Text className={styles.changelogDate}>
                      {strings.VersionHistoryEntry.replace('{0}', entry.version).replace('{1}', DateUtils.formatFull(entry.created)).replace('{2}', entry.editorName)}
                    </Text>
                  </div>
                  {entry.comment && (
                    <Text className={styles.changelogMessage}>{entry.comment}</Text>
                  )}
                </div>
              ))}
              
              {changelogMode === 'custom' && process.changeLog && process.changeLog.split('\n\n').map((entry, index) => {
                // Parse entry format: [timestamp] user: message
                const match = entry.match(/^\[([^\]]+)\]\s*([^:]+):\s*(.+)$/);
                if (match) {
                  const [, timestamp, user, message] = match;
                  const date = new Date(timestamp);
                  return (
                    <div key={index} className={styles.changelogEntry}>
                      <div className={styles.changelogMeta}>
                        <Icon iconName="History" />
                        <Text className={styles.changelogDate}>
                          {DateUtils.formatFull(date)} by {user.trim()}
                        </Text>
                      </div>
                      <Text className={styles.changelogMessage}>{message.trim()}</Text>
                    </div>
                  );
                }
                // Fallback for entries without proper format
                return entry.trim() ? (
                  <div key={index} className={styles.changelogEntry}>
                    <Text className={styles.changelogMessage}>{entry}</Text>
                  </div>
                ) : null;
              })}
            </div>
          </div>
        )}
      </div>
    </div>
  );
};
