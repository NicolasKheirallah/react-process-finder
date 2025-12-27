import * as React from 'react';
import { IconButton, Text, Dropdown, IDropdownOption } from '@fluentui/react';
import styles from './Pagination.module.scss';

// Localization strings
import * as strings from 'ProcessFinderWebPartStrings';

export interface IPaginationProps {
  currentPage: number;
  totalItems: number;
  pageSize: number;
  onPageChange: (page: number) => void;
  onPageSizeChange: (size: number) => void;
  pageSizeOptions?: number[];
}

export const Pagination: React.FC<IPaginationProps> = ({
  currentPage,
  totalItems,
  pageSize,
  onPageChange,
  onPageSizeChange,
  pageSizeOptions = [10, 25, 50, 100]
}) => {
  const totalPages = Math.ceil(totalItems / pageSize);
  const startItem = (currentPage - 1) * pageSize + 1;
  const endItem = Math.min(currentPage * pageSize, totalItems);

  const pageSizeDropdownOptions: IDropdownOption[] = pageSizeOptions.map(size => ({
    key: size,
    text: `${size} ${strings.PerPage || 'per page'}`
  }));

  const handlePreviousPage = (): void => {
    if (currentPage > 1) {
      onPageChange(currentPage - 1);
    }
  };

  const handleNextPage = (): void => {
    if (currentPage < totalPages) {
      onPageChange(currentPage + 1);
    }
  };

  const handleFirstPage = (): void => {
    onPageChange(1);
  };

  const handleLastPage = (): void => {
    onPageChange(totalPages);
  };

  if (totalItems === 0) {
    return null;
  }

  return (
    <div className={styles.pagination}>
      <div className={styles.paginationInfo}>
        <Text>
          {strings.Showing || 'Showing'} {startItem}-{endItem} {strings.Of || 'of'} {totalItems}
        </Text>
      </div>

      <div className={styles.paginationControls}>
        <IconButton
          iconProps={{ iconName: 'DoubleChevronLeft' }}
          title={strings.FirstPage || 'First page'}
          ariaLabel={strings.FirstPage || 'First page'}
          disabled={currentPage === 1}
          onClick={handleFirstPage}
        />
        <IconButton
          iconProps={{ iconName: 'ChevronLeft' }}
          title={strings.PreviousPage || 'Previous page'}
          ariaLabel={strings.PreviousPage || 'Previous page'}
          disabled={currentPage === 1}
          onClick={handlePreviousPage}
        />

        <Text className={styles.pageIndicator}>
          {strings.Page || 'Page'} {currentPage} {strings.Of || 'of'} {totalPages}
        </Text>

        <IconButton
          iconProps={{ iconName: 'ChevronRight' }}
          title={strings.NextPage || 'Next page'}
          ariaLabel={strings.NextPage || 'Next page'}
          disabled={currentPage === totalPages}
          onClick={handleNextPage}
        />
        <IconButton
          iconProps={{ iconName: 'DoubleChevronRight' }}
          title={strings.LastPage || 'Last page'}
          ariaLabel={strings.LastPage || 'Last page'}
          disabled={currentPage === totalPages}
          onClick={handleLastPage}
        />
      </div>

      <div className={styles.pageSizeControl}>
        <Dropdown
          selectedKey={pageSize}
          options={pageSizeDropdownOptions}
          onChange={(_, option) => option && onPageSizeChange(option.key as number)}
          styles={{
            dropdown: { minWidth: 120 },
            root: { display: 'inline-flex', alignItems: 'center' }
          }}
        />
      </div>
    </div>
  );
};
