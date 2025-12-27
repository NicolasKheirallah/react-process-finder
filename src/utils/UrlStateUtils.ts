/**
 * URL State Management Utilities
 * Persists and restores filter state to/from URL query parameters
 */

export interface IUrlFilterState {
  search?: string;
  category?: string;
  sort?: string;
  status?: string;
  owner?: string;
  featured?: string;
}

/**
 * Parse URL search params into filter state
 */
export function parseUrlFilters(): IUrlFilterState {
  if (typeof window === 'undefined') return {};
  
  const params = new URLSearchParams(window.location.search);
  const state: IUrlFilterState = {};
  
  const search = params.get('q');
  if (search) state.search = search;
  
  const category = params.get('category');
  if (category) state.category = category;
  
  const sort = params.get('sort');
  if (sort) state.sort = sort;
  
  const status = params.get('status');
  if (status) state.status = status;
  
  const owner = params.get('owner');
  if (owner) state.owner = owner;
  
  const featured = params.get('featured');
  if (featured) state.featured = featured;
  
  return state;
}

/**
 * Update URL with current filter state without page reload
 */
export function updateUrlFilters(filters: IUrlFilterState): void {
  if (typeof window === 'undefined') return;
  
  const params = new URLSearchParams();
  
  if (filters.search) params.set('q', filters.search);
  if (filters.category && filters.category !== 'All') params.set('category', filters.category);
  if (filters.sort && filters.sort !== 'title') params.set('sort', filters.sort);
  if (filters.status) params.set('status', filters.status);
  if (filters.owner) params.set('owner', filters.owner);
  if (filters.featured) params.set('featured', filters.featured);
  
  const queryString = params.toString();
  const newUrl = queryString 
    ? `${window.location.pathname}?${queryString}`
    : window.location.pathname;
  
  // Use replaceState to avoid adding to browser history for every filter change
  window.history.replaceState(null, '', newUrl);
}

/**
 * Clear all URL filters
 */
export function clearUrlFilters(): void {
  if (typeof window === 'undefined') return;
  window.history.replaceState(null, '', window.location.pathname);
}

/**
 * Check if URL has any filters
 */
export function hasUrlFilters(): boolean {
  if (typeof window === 'undefined') return false;
  return window.location.search.length > 0;
}
