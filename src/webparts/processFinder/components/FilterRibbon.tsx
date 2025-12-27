import * as React from 'react';
import {
  Text,
  DefaultButton,
  ContextualMenu,
  IContextualMenuItem
} from '@fluentui/react';
import { ProcessCategory } from '../../../models/IProcess';
import styles from './FilterRibbon.module.scss';



interface IFilterRibbonProps {
  selectedCategory: ProcessCategory;
  onSelectCategory: (category: ProcessCategory) => void;
  bulkSelectionMode: boolean;
  selectedCount: number;
  totalCount: number;
  filteredCount: number;
  onSelectAll: () => void;
  onDeselectAll: () => void;
  onBulkFavorite: () => void;
  onBulkUnfavorite: () => void;
  onBulkPin: () => void;
  onBulkUnpin: () => void;
}

export const FilterRibbon: React.FC<IFilterRibbonProps> = ({
  selectedCategory,
  onSelectCategory,
  bulkSelectionMode,
  selectedCount,
  filteredCount,
  onSelectAll,
  onDeselectAll,
  onBulkFavorite,
  onBulkUnfavorite,
  onBulkPin,
  onBulkUnpin
}) => {
  const [categoryMenuTarget, setCategoryMenuTarget] = React.useState<HTMLElement | null>(null);

  const categoryMenuItems: IContextualMenuItem[] = [
    { key: 'all', text: 'All Categories', onClick: () => onSelectCategory(ProcessCategory.All) },
    { key: 'hr', text: 'HR', onClick: () => onSelectCategory(ProcessCategory.HR) },
    { key: 'it', text: 'IT', onClick: () => onSelectCategory(ProcessCategory.IT) },
    { key: 'finance', text: 'Finance', onClick: () => onSelectCategory(ProcessCategory.Finance) },
    { key: 'legal', text: 'Legal', onClick: () => onSelectCategory(ProcessCategory.Legal) },
    { key: 'operations', text: 'Operations', onClick: () => onSelectCategory(ProcessCategory.Operations) }
  ];

  // If in bulk selection mode, show the bulk actions toolbar
  if (bulkSelectionMode) {
    return (
      <div className={`${styles.filterRibbon} ${styles.filterRibbonBulk}`}>
        <div className={styles.filterGroup}>
          <Text variant="medium" className={styles.selectionCount}>
            {selectedCount} selected
          </Text>
          <DefaultButton
            iconProps={{ iconName: 'CheckList' }}
            text="Select All"
            onClick={onSelectAll}
            disabled={selectedCount === filteredCount}
          />
          <DefaultButton
            iconProps={{ iconName: 'Cancel' }}
            text="Deselect All"
            onClick={onDeselectAll}
            disabled={selectedCount === 0}
          />
        </div>
        <div className={styles.filterGroup}>
          <DefaultButton
            iconProps={{ iconName: 'FavoriteStar' }}
            text="Add to Favorites"
            onClick={onBulkFavorite}
            disabled={selectedCount === 0}
          />
          <DefaultButton
            iconProps={{ iconName: 'FavoriteStarFill' }}
            text="Remove from Favorites"
            onClick={onBulkUnfavorite}
            disabled={selectedCount === 0}
          />
          <DefaultButton
            iconProps={{ iconName: 'Pin' }}
            text="Pin"
            onClick={onBulkPin}
            disabled={selectedCount === 0}
          />
          <DefaultButton
            iconProps={{ iconName: 'Unpin' }}
            text="Unpin"
            onClick={onBulkUnpin}
            disabled={selectedCount === 0}
          />
        </div>
      </div>
    );
  }

  // Standard filter ribbon
  return (
    <div className={styles.filterRibbon}>
      <div className={styles.filterGroup}>
        <Text className={styles.filterLabel}>Category</Text>
        <DefaultButton
          text={selectedCategory === ProcessCategory.All ? 'All' : selectedCategory}
          onClick={(e) => setCategoryMenuTarget(e.currentTarget as HTMLElement)}
        />
        <ContextualMenu
          items={categoryMenuItems}
          hidden={!categoryMenuTarget}
          target={categoryMenuTarget}
          onDismiss={() => setCategoryMenuTarget(null)}
        />
      </div>
    </div>
  );
};
