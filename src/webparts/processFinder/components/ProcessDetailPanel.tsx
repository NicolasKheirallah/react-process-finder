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
  PersonaSize
} from '@fluentui/react';
import { LivePersona } from "@pnp/spfx-controls-react/lib/LivePersona";
import { ServiceScope } from '@microsoft/sp-core-library';
import { IProcess } from '../../../models/IProcess';
import { DateUtils } from '../../../utils/DateUtils';
import { ProcessService } from '../../../services/ProcessService';
import * as strings from 'ProcessFinderWebPartStrings';
import styles from './ProcessDetailPanel.module.scss';



interface IProcessDetailPanelProps {
  process: IProcess | null;
  isFavorite: boolean;
  processService: ProcessService | null;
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
  onClose,
  onToggleFavorite,
  onShare,
  serviceScope,
  allProcesses,
  onSelectProcess
}) => {
  const [loadingSteps, setLoadingSteps] = React.useState<boolean>(false);
  const [steps, setSteps] = React.useState<any[]>([]);
  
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
    if (!process) {
      setSteps([]);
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
          setLoadingSteps(false);
        });
    } else {
      setSteps(process.steps || []);
    }
  }, [process, processService]);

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
          {process.primaryAction && (
            <PrimaryButton
              onClick={() => window.open(process.primaryAction?.url || '', '_blank', 'noopener,noreferrer')}
            >
              {process.primaryAction.label}
            </PrimaryButton>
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

      <div className={styles.detailBody}>
        {/* Description */}
        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.Description}</Text>
          <Text className={styles.sectionContent}>{process.summary}</Text>
        </div>

        {/* Steps - Lazy Loaded */}
        <div className={styles.detailSection}>
          <Text className={styles.sectionHeading}>{strings.Steps}</Text>
          {loadingSteps ? (
            <Spinner size={SpinnerSize.small} label={strings.LoadingSteps} />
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

        {/* Parent Process */}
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

        {/* Sub-Processes */}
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

        {/* Related Processes */}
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

        {/* Version History / Changelog */}
        {process.changeLog && (
          <div className={styles.detailSection}>
            <Text className={styles.sectionHeading}>{strings.VersionHistory}</Text>
            <Text className={styles.sectionContent}>{process.changeLog}</Text>
          </div>
        )}

        {/* Owner */}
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
                />
              }
            />
          </div>
        </div>

        {/* Metadata */}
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
      </div>
    </div>
  );
};
