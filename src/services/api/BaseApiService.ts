/**
 * Base API Service
 * Common HTTP utilities, error handling, and abort controller management
 */
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';

export interface IApiError {
  message: string;
  status?: number;
  details?: unknown;
}

export class ApiError extends Error {
  public status?: number;
  public details?: unknown;

  constructor(message: string, status?: number, details?: unknown) {
    super(message);
    this.name = 'ApiError';
    this.status = status;
    this.details = details;
  }
}

export class BaseApiService {
  protected context: WebPartContext;
  protected abortController: AbortController | null = null;

  constructor(context: WebPartContext) {
    this.context = context;
  }

  /**
   * Get the absolute URL of the current site
   */
  protected get siteUrl(): string {
    return this.context.pageContext.web.absoluteUrl;
  }

  /**
   * Creates an AbortController for cancellable requests
   */
  protected createAbortController(): AbortController {
    this.cancelPendingRequests();
    this.abortController = new AbortController();
    return this.abortController;
  }

  /**
   * Cancel any pending API requests
   */
  public cancelPendingRequests(): void {
    if (this.abortController) {
      this.abortController.abort();
      this.abortController = null;
    }
  }

  /**
   * Perform a GET request
   */
  protected async get<T>(endpoint: string, options?: Partial<ISPHttpClientOptions>): Promise<T> {
    const url = endpoint.startsWith('http') ? endpoint : `${this.siteUrl}${endpoint}`;
    
    try {
      const defaultOptions: ISPHttpClientOptions = {

      };

      const response: SPHttpClientResponse = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        { ...defaultOptions, ...options }
      );

      if (!response.ok) {
        if (response.status === 429) {
             const retryAfter = response.headers.get('Retry-After');
             console.warn(`Throttled by SharePoint. Retry after ${retryAfter || 'unknown'} seconds.`);
             throw new ApiError(
                `Too Many Requests. Please try again in ${retryAfter || 60} seconds.`,
                429,
                { retryAfter: retryAfter ? parseInt(retryAfter, 10) : 60 }
             );
        }

        console.error(`API Error for ${url}: ${response.status} ${response.statusText}`);
        throw new ApiError(
          `HTTP ${response.status}: ${response.statusText}`,
          response.status
        );
      }

      return await response.json() as T;
    } catch (error) {
      if (error instanceof ApiError) throw error;
      if (error instanceof Error && error.name === 'AbortError') throw error;
      throw new ApiError(error instanceof Error ? error.message : 'Unknown error');
    }
  }

  /**
   * Perform a POST request
   */
  protected async post<T>(endpoint: string, body: unknown, options?: Partial<ISPHttpClientOptions>): Promise<T> {
    const url = endpoint.startsWith('http') ? endpoint : `${this.siteUrl}${endpoint}`;
    
    const defaultOptions: ISPHttpClientOptions = {
        headers: {
          'Content-type': 'application/json'
        },
      body: JSON.stringify(body)
    };

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        { ...defaultOptions, ...options }
      );

      if (!response.ok) {
        throw new ApiError(
          `HTTP ${response.status}: ${response.statusText}`,
          response.status
        );
      }

      // Some POST requests may not return content
      const text = await response.text();
      return text ? JSON.parse(text) as T : {} as T;
    } catch (error) {
      if (error instanceof ApiError) throw error;
      throw new ApiError(error instanceof Error ? error.message : 'Unknown error');
    }
  }

  /**
   * Perform a PATCH request (for updates)
   */
  protected async patch<T>(endpoint: string, body: unknown, options?: Partial<ISPHttpClientOptions>): Promise<T> {
    const url = endpoint.startsWith('http') ? endpoint : `${this.siteUrl}${endpoint}`;
    
    const defaultOptions: ISPHttpClientOptions = {
        headers: {
          'Content-type': 'application/json',
          'X-HTTP-Method': 'MERGE',
          'If-Match': '*'
        },
      body: JSON.stringify(body)
    };

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        { ...defaultOptions, ...options }
      );

      if (!response.ok) {
        throw new ApiError(
          `HTTP ${response.status}: ${response.statusText}`,
          response.status
        );
      }

      const text = await response.text();
      return text ? JSON.parse(text) as T : {} as T;
    } catch (error) {
      if (error instanceof ApiError) throw error;
      throw new ApiError(error instanceof Error ? error.message : 'Unknown error');
    }
  }

  /**
   * Perform a DELETE request
   */
  protected async deleteRequest(endpoint: string, options?: Partial<ISPHttpClientOptions>): Promise<void> {
    const url = endpoint.startsWith('http') ? endpoint : `${this.siteUrl}${endpoint}`;
    
    const defaultOptions: ISPHttpClientOptions = {
      headers: {
        'X-HTTP-Method': 'DELETE',
        'If-Match': '*'
      }
    };

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.post(
        url,
        SPHttpClient.configurations.v1,
        { ...defaultOptions, ...options }
      );

      if (!response.ok) {
        throw new ApiError(
          `HTTP ${response.status}: ${response.statusText}`,
          response.status
        );
      }
    } catch (error) {
      if (error instanceof ApiError) throw error;
      throw new ApiError(error instanceof Error ? error.message : 'Unknown error');
    }
  }

  /**
   * Check if a list exists
   */
  protected async listExists(listName: string): Promise<boolean> {
    try {
      await this.get(`/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')?$select=Id`);
      return true;
    } catch {
      return false;
    }
  }

  /**
   * Get list by title
   */
  protected async getListByTitle<T>(listName: string, select?: string, expand?: string): Promise<T> {
    let endpoint = `/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')`;
    const params: string[] = [];
    if (select) params.push(`$select=${select}`);
    if (expand) params.push(`$expand=${expand}`);
    if (params.length) endpoint += `?${params.join('&')}`;
    
    return this.get<T>(endpoint);
  }

  /**
   * Get items from a list
   */
  protected async getListItems<T>(
    listName: string, 
    options?: {
      select?: string;
      expand?: string;
      filter?: string;
      orderBy?: string;
      top?: number;
    }
  ): Promise<{ value: T[] }> {
    let endpoint = `/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items`;
    const params: string[] = [];
    
    if (options?.select) params.push(`$select=${options.select}`);
    if (options?.expand) params.push(`$expand=${options.expand}`);
    if (options?.filter) params.push(`$filter=${options.filter}`);
    if (options?.orderBy) params.push(`$orderby=${options.orderBy}`);
    if (options?.top) params.push(`$top=${options.top}`);
    
    if (params.length) endpoint += `?${params.join('&')}`;
    
    return this.get<{ value: T[] }>(endpoint);
  }
}
