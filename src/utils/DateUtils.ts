/**
 * Date formatting utilities for the Process Finder web part
 * Provides relative date formatting (e.g., "2 days ago") and localized formatting
 */

export class DateUtils {
  /**
   * Format a date as relative time (e.g., "2 hours ago", "3 days ago")
   * Falls back to absolute date for dates older than 30 days
   */
  public static formatRelative(date: Date | string | null | undefined): string {
    if (!date) return 'Never';

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const now = new Date();
    const diffMs = now.getTime() - dateObj.getTime();
    const diffSeconds = Math.floor(diffMs / 1000);
    const diffMinutes = Math.floor(diffSeconds / 60);
    const diffHours = Math.floor(diffMinutes / 60);
    const diffDays = Math.floor(diffHours / 24);

    if (diffSeconds < 60) {
      return 'Just now';
    }

    if (diffMinutes < 60) {
      return `${diffMinutes} ${diffMinutes === 1 ? 'minute' : 'minutes'} ago`;
    }

    if (diffHours < 24) {
      return `${diffHours} ${diffHours === 1 ? 'hour' : 'hours'} ago`;
    }

    if (diffDays < 30) {
      return `${diffDays} ${diffDays === 1 ? 'day' : 'days'} ago`;
    }

    return this.formatAbsolute(dateObj);
  }

  /**
   * Format a date in localized absolute format
   * Examples: "Jan 15, 2024" (en-US), "15 jan. 2024" (sv-SE)
   */
  public static formatAbsolute(date: Date | string | null | undefined, locale?: string): string {
    if (!date) return 'Not available';

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const userLocale = locale || (navigator.language || 'en-US');

    return dateObj.toLocaleDateString(userLocale, {
      year: 'numeric',
      month: 'short',
      day: 'numeric'
    });
  }

  /**
   * Format a date with both relative and absolute
   * Example: "2 days ago (Jan 15, 2024)"
   */
  public static formatFull(date: Date | string | null | undefined, locale?: string): string {
    if (!date) return 'Not available';

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const relative = this.formatRelative(dateObj);
    const absolute = this.formatAbsolute(dateObj, locale);

    if (relative.includes(',')) {
      return relative;
    }

    return `${relative} (${absolute})`;
  }

  /**
   * Get a short time string (e.g., "2:30 PM")
   */
  public static formatTime(date: Date | string | null | undefined, locale?: string): string {
    if (!date) return '';

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const userLocale = locale || (navigator.language || 'en-US');

    return dateObj.toLocaleTimeString(userLocale, {
      hour: 'numeric',
      minute: '2-digit',
      hour12: true
    });
  }

  /**
   * Check if a date is stale (older than threshold)
   * @param date - The date to check
   * @param thresholdDays - Number of days to consider stale (default: 180)
   */
  public static isStale(date: Date | string | null | undefined, thresholdDays: number = 180): boolean {
    if (!date) return true;

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const now = new Date();
    const diffMs = now.getTime() - dateObj.getTime();
    const diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));

    return diffDays > thresholdDays;
  }

  /**
   * Get days until a future date or days since a past date
   */
  public static getDaysFromNow(date: Date | string | null | undefined): number {
    if (!date) return 0;

    const dateObj = typeof date === 'string' ? new Date(date) : date;
    const now = new Date();
    const diffMs = dateObj.getTime() - now.getTime();
    const diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));

    return diffDays;
  }
}
