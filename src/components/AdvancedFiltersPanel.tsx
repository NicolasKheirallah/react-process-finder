import * as React from 'react';
import {
  Panel,
  PanelType,
  DefaultButton,
  PrimaryButton,
  Checkbox,
  Text,
  Separator,
  Label
} from '@fluentui/react';
import { ProcessCategory, ProcessStatus } from '../models/IProcess';
import styles from './AdvancedFiltersPanel.module.scss';
import * as strings from 'ProcessFinderWebPartStrings';



export interface IAdvancedFilters {
  selectedCategories: ProcessCategory[];
  selectedStatuses: ProcessStatus[];
  dateFrom: string | null;
  dateTo: string | null;
  showFavoritesOnly: boolean;
  showFeaturedOnly: boolean;
}

interface IAdvancedFiltersPanelProps {
  isOpen: boolean;
  onDismiss: () => void;
  filters: IAdvancedFilters;
  onFiltersChange: (filters: IAdvancedFilters) => void;
  processCount: number;
}

export const AdvancedFiltersPanel: React.FC<IAdvancedFiltersPanelProps> = ({
  isOpen,
  onDismiss,
  filters,
  onFiltersChange,
  processCount
}) => {
  const handleCategoryToggle = (category: ProcessCategory): void => {
    const updated = filters.selectedCategories.includes(category)
      ? filters.selectedCategories.filter(c => c !== category)
      : [...filters.selectedCategories, category];

    onFiltersChange({ ...filters, selectedCategories: updated });
  };

  const handleStatusToggle = (status: ProcessStatus): void => {
    const updated = filters.selectedStatuses.includes(status)
      ? filters.selectedStatuses.filter(s => s !== status)
      : [...filters.selectedStatuses, status];

    onFiltersChange({ ...filters, selectedStatuses: updated });
  };

  const handleReset = (): void => {
    onFiltersChange({
      selectedCategories: [],
      selectedStatuses: [],
      dateFrom: null,
      dateTo: null,
      showFavoritesOnly: false,
      showFeaturedOnly: false
    });
  };

  const getActiveFilterCount = (): number => {
    let count = 0;
    if (filters.selectedCategories.length > 0) count++;
    if (filters.selectedStatuses.length > 0) count++;
    if (filters.dateFrom || filters.dateTo) count++;
    if (filters.showFavoritesOnly) count++;
    if (filters.showFeaturedOnly) count++;
    return count;
  };

  const getCategoryBadgeClass = (category: string): string => {
    const classMap: Record<string, string> = {
      'HR': styles.badgeHR,
      'IT': styles.badgeIT,
      'Finance': styles.badgeFinance,
      'Legal': styles.badgeLegal,
      'Operations': styles.badgeOperations
    };
    return classMap[category] || styles.badgeOperations;
  };

  const getStatusBadgeClass = (status: ProcessStatus): string => {
    const classMap: Record<ProcessStatus, string> = {
      [ProcessStatus.Approved]: styles.badgeApproved,
      [ProcessStatus.Draft]: styles.badgeDraft,
      [ProcessStatus.PendingReview]: styles.badgePending,
      [ProcessStatus.Deprecated]: styles.badgeDeprecated,
      [ProcessStatus.NeedsUpdate]: styles.badgeNeedsUpdate
    };
    return classMap[status] || styles.badgeOperations;
  };

  const activeFilterCount = getActiveFilterCount();

  const onRenderFooterContent = (): JSX.Element => (
    <div className={styles.actionButtons}>
      <DefaultButton
        iconProps={{ iconName: 'Refresh' }}
        onClick={handleReset}
        disabled={activeFilterCount === 0}
      >
        {strings.ResetFilters}
      </DefaultButton>
      <PrimaryButton onClick={onDismiss}>
        {strings.ApplyFilters}
      </PrimaryButton>
    </div>
  );

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onDismiss}
      type={PanelType.medium}
      headerText={`${strings.AdvancedFilters}${activeFilterCount > 0 ? '' : ''}`}
      closeButtonAriaLabel={strings.Close}
      onRenderFooterContent={onRenderFooterContent}
      isFooterAtBottom={true}
    >
      <div className={styles.panelBody}>
        {activeFilterCount > 0 && (
          <span className={styles.filterCount}>{activeFilterCount}</span>
        )}

        {/* Quick Filters */}
        <div className={styles.filterSection}>
          <Text className={styles.sectionTitle}>{strings.QuickFilters}</Text>
          <div className={styles.checkboxGroup}>
            <Checkbox
              checked={filters.showFavoritesOnly}
              onChange={(_, checked) => onFiltersChange({ ...filters, showFavoritesOnly: checked || false })}
              label={strings.ShowFavoritesOnly}
            />
            <Checkbox
              checked={filters.showFeaturedOnly}
              onChange={(_, checked) => onFiltersChange({ ...filters, showFeaturedOnly: checked || false })}
              label={strings.ShowFeaturedOnly}
            />
          </div>
        </div>

        <Separator />

        {/* Category Filters */}
        <div className={styles.filterSection}>
          <Text className={styles.sectionTitle}>{strings.CategoryFilterLabel}s</Text>
          <div className={styles.checkboxGroup}>
            {Object.values(ProcessCategory)
              .filter(cat => cat !== ProcessCategory.All)
              .map(category => (
                <div key={category} className={styles.checkboxWrapper}>
                  <Checkbox
                    checked={filters.selectedCategories.includes(category)}
                    onChange={() => handleCategoryToggle(category)}
                    label={category}
                  />
                  <span className={`${styles.badge} ${getCategoryBadgeClass(category)}`}>
                    {category}
                  </span>
                </div>
              ))}
          </div>
        </div>

        <Separator />

        {/* Status Filters */}
        <div className={styles.filterSection}>
          <Text className={styles.sectionTitle}>{strings.Status}</Text>
          <div className={styles.checkboxGroup}>
            {Object.values(ProcessStatus).map(status => (
              <div key={status} className={styles.checkboxWrapper}>
                <Checkbox
                  checked={filters.selectedStatuses.includes(status)}
                  onChange={() => handleStatusToggle(status)}
                  label={status}
                />
                <span className={`${styles.badge} ${getStatusBadgeClass(status)}`}>
                  {status}
                </span>
              </div>
            ))}
          </div>
        </div>

        <Separator />

        {/* Date Range Filters */}
        <div className={styles.filterSection}>
          <Text className={styles.sectionTitle}>{strings.LastReviewed}</Text>
          <div className={styles.dateInputGroup}>
            <Label htmlFor="dateFrom">{strings.From}</Label>
            <input
              id="dateFrom"
              type="date"
              className={styles.dateInput}
              value={filters.dateFrom || ''}
              onChange={(e) => onFiltersChange({ ...filters, dateFrom: e.target.value || null })}
            />
            <Label htmlFor="dateTo" className={styles.dateLabel}>{strings.To}</Label>
            <input
              id="dateTo"
              type="date"
              className={styles.dateInput}
              value={filters.dateTo || ''}
              onChange={(e) => onFiltersChange({ ...filters, dateTo: e.target.value || null })}
            />
          </div>
        </div>

        <Separator />

        {/* Results Summary */}
        <div>
          <Text>
            {strings.Showing} <strong>{strings.ProcessesCount.replace('{0}', processCount.toString())}</strong>
          </Text>
        </div>
      </div>
    </Panel>
  );
};
