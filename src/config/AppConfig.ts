/**
 * Application configuration constants
 * Centralized configuration following Microsoft best practices
 */

export class AppConfig {
  /**
   * Cache configuration
   */
  public static readonly CACHE = {
    /** Cache duration in milliseconds (5 minutes) */
    DURATION_MS: 5 * 60 * 1000,
    /** Cache key prefix */
    KEY_PREFIX: 'processFinder_',
    /** Main cache key for processes */
    PROCESSES_KEY: 'processFinder_cache'
  } as const;

  /**
   * Search and filter configuration
   */
  public static readonly SEARCH = {
    /** Debounce delay for search input in milliseconds */
    DEBOUNCE_DELAY_MS: 300,
    /** Minimum characters required for search */
    MIN_SEARCH_LENGTH: 0,
    /** Maximum search results to display */
    MAX_RESULTS: 5000
  } as const;

  /**
   * UI configuration
   */
  public static readonly UI = {
    /** Number of recently viewed processes to track */
    MAX_RECENT_ITEMS: 5,
    /** Number of skeleton cards to show during loading */
    SKELETON_CARD_COUNT: 6,
    /** Default number of processes to show */
    DEFAULT_PAGE_SIZE: 50,
    /** Minimum touch target size (accessibility) */
    MIN_TOUCH_TARGET_PX: 44
  } as const;

  /**
   * Process configuration
   */
  public static readonly PROCESS = {
    /** Threshold for "most used" filter (uses per month) */
    MOST_USED_THRESHOLD: 100,
    /** Default review age threshold in days */
    DEFAULT_REVIEW_AGE_DAYS: 90,
    /** Process categories */
    CATEGORIES: ['All', 'HR', 'IT', 'Finance', 'Legal', 'Operations'] as const
  } as const;

  /**
   * SharePoint list names
   */
  public static readonly LISTS = {
    /** Process catalog list name */
    PROCESS_CATALOG: 'ProcessCatalog',
    /** Process steps list name */
    PROCESS_STEPS: 'ProcessSteps',
    /** Feedback list name */
    FEEDBACK: 'ProcessFeedback'
  } as const;

  /**
   * Accessibility configuration
   */
  public static readonly A11Y = {
    /** ARIA live region announcement delay */
    ANNOUNCEMENT_DELAY_MS: 1000,
    /** Skip link offset */
    SKIP_LINK_OFFSET_PX: 40
  } as const;

  /**
   * Performance configuration
   */
  public static readonly PERFORMANCE = {
    /** Enable React.memo for components */
    USE_MEMO: true,
    /** Enable virtualization for large lists */
    USE_VIRTUALIZATION: false,
    /** Threshold for enabling virtualization */
    VIRTUALIZATION_THRESHOLD: 100
  } as const;

  /**
   * Error messages
   */
  public static readonly ERRORS = {
    LOAD_FAILED: 'Failed to load processes. Please try again.',
    LIST_NOT_FOUND: 'Process catalog list not found. Please check your SharePoint configuration.',
    NETWORK_ERROR: 'Network error occurred. Please check your connection.',
    GENERIC: 'An unexpected error occurred. Please contact your administrator.'
  } as const;

  /**
   * Success messages
   */
  public static readonly MESSAGES = {
    LOAD_SUCCESS: 'Processes loaded successfully',
    FAVORITE_ADDED: 'Added to favorites',
    FAVORITE_REMOVED: 'Removed from favorites',
    FEEDBACK_SUBMITTED: 'Thank you for your feedback!'
  } as const;
}

/**
 * Type-safe configuration accessor
 */
export type AppConfigType = typeof AppConfig;
