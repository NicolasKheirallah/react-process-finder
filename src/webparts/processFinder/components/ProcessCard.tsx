import * as React from "react";
import {
  DocumentCard,
  DocumentCardDetails,
  Text,
  IconButton,
  TooltipHost,
  Checkbox,
  IButtonStyles,
  Persona,
  PersonaSize,
  useTheme,
} from "@fluentui/react";
import { LivePersona } from "@pnp/spfx-controls-react/lib/LivePersona";
import { ServiceScope } from "@microsoft/sp-core-library";
import { IProcess } from "../../../models/IProcess";
import { ProcessUIUtils } from "../../../utils/ProcessUIUtils";
import * as strings from "ProcessFinderWebPartStrings";
import styles from './ProcessCard.module.scss';


interface IProcessCardProps {
  process: IProcess;
  isSelected: boolean;
  isFavorite: boolean;
  isPinned: boolean;
  viewMode: "grid" | "list";
  viewDensity: "compact" | "comfortable" | "cozy";
  searchQuery: string;
  bulkSelectionMode: boolean;
  isChecked: boolean;
  onSelect: (process: IProcess) => void;
  onToggleFavorite: (processId: number, e: React.MouseEvent) => void;
  onTogglePin: (processId: number, e: React.MouseEvent) => void;
  onShare: (process: IProcess, e: React.MouseEvent) => void;
  onCheckboxChange: (processId: number, checked: boolean) => void;
  serviceScope: ServiceScope;
}

export const ProcessCard: React.FC<IProcessCardProps> = ({
  process,
  isSelected,
  isFavorite,
  isPinned,
  viewMode,
  viewDensity,
  searchQuery,
  bulkSelectionMode,
  isChecked,
  onSelect,
  onToggleFavorite,
  onTogglePin,
  onShare,
  onCheckboxChange,
  serviceScope,
}) => {
  const [isHovered, setIsHovered] = React.useState(false);
  const theme = useTheme();

  const iconButtonStyles: IButtonStyles = {
    root: { color: theme.palette.neutralSecondary },
    rootHovered: { color: theme.palette.themePrimary },
  };
  const handleKeyDown = (e: React.KeyboardEvent): void => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      if (bulkSelectionMode) {
        onCheckboxChange(process.id, !isChecked);
      } else {
        onSelect(process);
      }
    }
  };

  const getDensityClass = (): string => {
    switch (viewDensity) {
      case "compact":
        return styles.processCardCompact;
      case "cozy":
        return styles.processCardCozy;
      default:
        return styles.processCardComfortable;
    }
  };

  const getCategoryBadgeClass = (category: string): string => {
    switch (category) {
      case "HR":
        return styles.badgeHR;
      case "IT":
        return styles.badgeIT;
      case "Finance":
        return styles.badgeFinance;
      case "Legal":
        return styles.badgeLegal;
      case "Operations":
        return styles.badgeOperations;
      default:
        return styles.badgeOperations;
    }
  };

  const getCategoryIndicatorClass = (category: string): string => {
    switch (category) {
      case "HR": return styles.indicatorHR;
      case "IT": return styles.indicatorIT;
      case "Finance": return styles.indicatorFinance;
      case "Legal": return styles.indicatorLegal;
      case "Operations": return styles.indicatorOperations;
      default: return styles.indicatorOperations;
    }
  };

  const getStatusPillClass = (status: string): string => {
    switch (status) {
      case "Approved": return styles.statusApproved;
      case "Draft": return styles.statusDraft;
      case "Pending Review": return styles.statusPending;
      case "Deprecated": return styles.statusDeprecated;
      default: return styles.statusDraft;
    }
  };

  if (viewMode === "list") {
    return (
      <div
        className={`${styles.listItem} ${isSelected ? styles.listItemSelected : ""} ${isHovered ? styles.listItemHovered : ""}`}
        onClick={() =>
          bulkSelectionMode
            ? onCheckboxChange(process.id, !isChecked)
            : onSelect(process)
        }
        onMouseEnter={() => setIsHovered(true)}
        onMouseLeave={() => setIsHovered(false)}
        role="button"
        tabIndex={0}
        onKeyDown={handleKeyDown}
      >
        <div className={`${styles.listItemIndicator} ${getCategoryIndicatorClass(process.category)}`} />
        
        {bulkSelectionMode && (
          <div className={styles.listItemCheckbox} onClick={(e) => e.stopPropagation()}>
            <Checkbox
              checked={isChecked}
              onChange={(_, checked) => onCheckboxChange(process.id, checked || false)}
              ariaLabel={strings.SelectProcess}
            />
          </div>
        )}

        <div className={styles.listItemMain}>
          <div className={styles.listItemHeader}>
            <div className={styles.listItemTitleGroup}>
              <Text className={styles.listItemTitle}>
                {ProcessUIUtils.highlightText(process.title, searchQuery, styles.highlight)}
              </Text>
            </div>
            <div className={styles.listItemBadges}>
              <span className={`${styles.categoryPill} ${getCategoryBadgeClass(process.category)}`}>
                {process.category}
              </span>
              <span className={`${styles.statusPill} ${getStatusPillClass(process.status)}`}>
                {process.status}
              </span>
            </div>
          </div>

          <Text className={styles.listItemSummary}>
            {ProcessUIUtils.highlightText(process.summary, searchQuery, styles.highlight)}
          </Text>
        </div>

        <div className={styles.listItemOwner} onClick={(e) => e.stopPropagation()}>
          <LivePersona
            upn={process.owner.email}
            serviceScope={serviceScope as any}
            disableHover={!process.owner.email}
            template={
              <Persona
                text={process.owner.title || process.owner.name}
                size={PersonaSize.size24}
                hidePersonaDetails={true}
              />
            }
          />
          <Text className={styles.listItemOwnerName}>{process.owner.title || process.owner.name}</Text>
        </div>

        <div className={`${styles.listItemActions} ${isHovered ? styles.listItemActionsVisible : ""}`}>
          <TooltipHost content={isPinned ? strings.Unpin : strings.Pin}>
            <IconButton
              iconProps={{ iconName: isPinned ? "PinSolidOff12" : "Pin" }}
              styles={iconButtonStyles}
              ariaLabel={isPinned ? strings.Unpin : strings.Pin}
              onClick={(e) => {
                e.stopPropagation();
                onTogglePin(process.id, e as any);
              }}
            />
          </TooltipHost>
          <TooltipHost content={isFavorite ? strings.RemoveFromFavorites : strings.AddToFavorites}>
            <IconButton
              iconProps={{ iconName: isFavorite ? "FavoriteStarFill" : "FavoriteStar" }}
              styles={iconButtonStyles}
              ariaLabel={isFavorite ? strings.RemoveFromFavorites : strings.AddToFavorites}
              onClick={(e) => {
                e.stopPropagation();
                onToggleFavorite(process.id, e as any);
              }}
            />
          </TooltipHost>
          <TooltipHost content={strings.ShareLink}>
            <IconButton
              iconProps={{ iconName: "Share" }}
              styles={iconButtonStyles}
              ariaLabel={strings.ShareLink}
              onClick={(e) => {
                e.stopPropagation();
                onShare(process, e as any);
              }}
            />
          </TooltipHost>
        </div>
      </div>
    );
  }

  return (
    <DocumentCard
      className={`${styles.processCard} ${getDensityClass()} ${
        isSelected ? styles.processCardSelected : ""
      }`}
      onClick={() =>
        bulkSelectionMode
          ? onCheckboxChange(process.id, !isChecked)
          : onSelect(process)
      }
      onMouseEnter={() => setIsHovered(true)}
      onMouseLeave={() => setIsHovered(false)}
      onKeyDownCapture={handleKeyDown}
    >
      <DocumentCardDetails>
        <div className={styles.cardHeader}>
          <div className={styles.cardTitleRow}>
            {bulkSelectionMode && (
              <div onClick={(e) => e.stopPropagation()}>
                <Checkbox
                  checked={isChecked}
                  onChange={(_, checked) =>
                    onCheckboxChange(process.id, checked || false)
                  }
                  className={styles.checkboxContainer}
                />
              </div>
            )}
            <TooltipHost content={process.title}>
              <Text className={styles.cardTitle}>
                {ProcessUIUtils.highlightText(
                  process.title,
                  searchQuery,
                  styles.highlight
                )}
              </Text>
            </TooltipHost>
          </div>
          <div
            className={`${styles.cardActions} ${
              isHovered ? styles.cardActionsVisible : ""
            }`}
          >
            <TooltipHost content={isPinned ? strings.Unpin : strings.Pin}>
              <IconButton
                iconProps={{ iconName: isPinned ? "PinSolidOff12" : "Pin" }}
                styles={iconButtonStyles}
                onClick={(e) => {
                  e.stopPropagation();
                  onTogglePin(process.id, e as any);
                }}
              />
            </TooltipHost>
            <TooltipHost content={strings.ShareLink}>
              <IconButton
                iconProps={{ iconName: "Share" }}
                styles={iconButtonStyles}
                onClick={(e) => {
                  e.stopPropagation();
                  onShare(process, e as any);
                }}
              />
            </TooltipHost>
          </div>
        </div>

        <TooltipHost content={process.summary}>
          <Text className={styles.cardDescription}>
            {ProcessUIUtils.highlightText(
              process.summary,
              searchQuery,
              styles.highlight
            )}
          </Text>
        </TooltipHost>

        <div className={styles.cardFooter}>
          <div className={styles.cardBadges}>
            <span
              className={`${styles.badge} ${getCategoryBadgeClass(
                process.category
              )}`}
            >
              {process.category}
            </span>
            {isFavorite && (
              <span className={`${styles.badge} ${styles.badgeFavorite}`}>
                {strings.Favorites}
              </span>
            )}
            {isPinned && (
              <span className={`${styles.badge} ${styles.badgeOutline}`}>
                {strings.Pinned}
              </span>
            )}
          </div>
          <div onClick={(e) => e.stopPropagation()}>
            <TooltipHost
              content={strings.OwnerTooltip.replace(
                "{0}",
                process.owner.name || ""
              )}
            >
              <LivePersona
                upn={process.owner.email}
                serviceScope={serviceScope as any}
                disableHover={!process.owner.email}
                template={
                  <Persona
                    text={process.owner.title || process.owner.name}
                    secondaryText={process.owner.email}
                    size={PersonaSize.size24}
                    className={styles.personaContainer}
                  />
                }
              />
            </TooltipHost>
          </div>
        </div>
      </DocumentCardDetails>
    </DocumentCard>
  );
};
