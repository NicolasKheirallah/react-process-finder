import { IProcess, IProcessFilters, ProcessCategory, SortOption } from '../models/IProcess';
import { DateUtils } from './DateUtils';

export class ProcessSearchUtils {
  public static filterAndSortProcesses(
    processes: IProcess[],
    filters: IProcessFilters,
    mostUsedThreshold: number = 100
  ): IProcess[] {
    let filtered = [...processes];

    // Filter by category
    if (filters.category !== ProcessCategory.All) {
      filtered = filtered.filter(p => p.category === filters.category);
    }

    // Filter by search query
    if (filters.searchQuery && filters.searchQuery.trim().length > 0) {
      filtered = this.searchProcesses(filtered, filters.searchQuery);
    }

    // Filter by most used
    if (filters.showMostUsedOnly) {
      filtered = filtered.filter(p => (p.usesPerMonth || 0) >= mostUsedThreshold);
    }

    // Sort
    filtered = this.sortProcesses(filtered, filters.sortBy);

    return filtered;
  }

  public static searchProcesses(processes: IProcess[], query: string): IProcess[] {
    const lowerQuery = query.toLowerCase().trim();
    const terms = lowerQuery.split(' ').filter(t => t.length > 0);

    return processes.filter(process => {
      // Build searchable text
      const searchableText = [
        process.title,
        process.summary,
        process.owner.title,
        process.owner.name || '',
        ...(process.keywords || []),
        ...(process.synonyms || [])
      ].join(' ').toLowerCase();

      // Check if all terms match
      return terms.every(term => searchableText.includes(term));
    });
  }

  public static sortProcesses(processes: IProcess[], sortBy: SortOption): IProcess[] {
    const sorted = [...processes];

    switch (sortBy) {
      case SortOption.MostUsed:
        sorted.sort((a, b) => {
          const aUses = a.usesPerMonth || 0;
          const bUses = b.usesPerMonth || 0;
          if (bUses !== aUses) return bUses - aUses;
          return a.title.localeCompare(b.title);
        });
        break;

      case SortOption.RecentlyUpdated:
        sorted.sort((a, b) => {
          const aDate = a.lastReviewedDate || a.modified;
          const bDate = b.lastReviewedDate || b.modified;
          return bDate.getTime() - aDate.getTime();
        });
        break;

      case SortOption.Alphabetical:
        sorted.sort((a, b) => a.title.localeCompare(b.title));
        break;
    }

    // Featured items always come first
    return sorted.sort((a, b) => {
      if (a.isFeatured && !b.isFeatured) return -1;
      if (!a.isFeatured && b.isFeatured) return 1;
      return 0;
    });
  }

  /**
   * Check if a process is stale based on its review interval
   * Uses DateUtils.isStale internally
   */
  public static isProcessStale(process: IProcess, staleThresholdDays: number = 180): boolean {
    if (!process.reviewIntervalDays && !process.lastReviewedDate) {
      return false;
    }

    const referenceDate = process.lastReviewedDate || process.modified;
    const threshold = process.reviewIntervalDays || staleThresholdDays;

    return DateUtils.isStale(referenceDate, threshold);
  }

  /**
   * @deprecated Use DateUtils.formatRelative instead
   */
  public static formatDaysAgo(date: Date): string {
    return DateUtils.formatRelative(date);
  }



  public static getRelatedProcesses(
    process: IProcess,
    allProcesses: IProcess[]
  ): IProcess[] {
    if (!process.relatedProcessIds || process.relatedProcessIds.length === 0) {
      return [];
    }

    return allProcesses.filter(p =>
      process.relatedProcessIds!.includes(p.id)
    );
  }

  public static getSuggestedProcesses(
    processes: IProcess[],
    count: number = 5
  ): IProcess[] {
    // Return most used or featured processes
    const sorted = processes
      .filter(p => p.isFeatured || (p.usesPerMonth || 0) > 0)
      .sort((a, b) => {
        if (a.isFeatured && !b.isFeatured) return -1;
        if (!a.isFeatured && b.isFeatured) return 1;
        return (b.usesPerMonth || 0) - (a.usesPerMonth || 0);
      });

    return sorted.slice(0, count);
  }

  public static debounce<T extends (...args: any[]) => any>(
    func: T,
    wait: number
  ): (...args: Parameters<T>) => void {
    let timeout: number | null = null;

    return (...args: Parameters<T>) => {
      if (timeout) {
        clearTimeout(timeout);
      }

      timeout = setTimeout(() => {
        func(...args);
      }, wait);
    };
  }
}
