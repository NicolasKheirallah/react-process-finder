/**
 * Process Cache Service
 * Handles caching logic for processes
 */
import { IProcess } from '../../models/IProcess';
import { AppConfig } from '../../config/AppConfig';

export interface ICacheEntry<T> {
  data: T;
  timestamp: number;
}

export class ProcessCacheService {
  private readonly cacheKey = AppConfig.CACHE.PROCESSES_KEY;
  private readonly cacheDuration = AppConfig.CACHE.DURATION_MS;

  /**
   * Get cached processes if they exist and haven't expired
   */
  public get(): IProcess[] | null {
    try {
      const cached = sessionStorage.getItem(this.cacheKey);
      if (!cached) return null;

      const parsed: ICacheEntry<IProcess[]> = JSON.parse(cached);
      const now = Date.now();

      // Check if cache has expired
      if (now - parsed.timestamp > this.cacheDuration) {
        this.clear();
        return null;
      }

      // Rehydrate Date objects
      return parsed.data.map(process => ({
        ...process,
        lastReviewedDate: process.lastReviewedDate 
          ? new Date(process.lastReviewedDate) 
          : undefined,
        created: process.created 
          ? new Date(process.created) 
          : new Date(),
        modified: process.modified 
          ? new Date(process.modified) 
          : new Date()
      }));
    } catch (error) {
      console.error('Error reading from cache:', error);
      this.clear();
      return null;
    }
  }

  /**
   * Save processes to cache
   */
  public set(data: IProcess[]): void {
    try {
      const entry: ICacheEntry<IProcess[]> = {
        data,
        timestamp: Date.now()
      };
      sessionStorage.setItem(this.cacheKey, JSON.stringify(entry));
    } catch (error) {
      console.error('Error saving to cache:', error);
    }
  }

  /**
   * Clear the cache
   */
  public clear(): void {
    sessionStorage.removeItem(this.cacheKey);
  }

  /**
   * Check if cache exists and is valid
   */
  public isValid(): boolean {
    return this.get() !== null;
  }

  /**
   * Get cache age in milliseconds
   */
  public getAge(): number | null {
    try {
      const cached = sessionStorage.getItem(this.cacheKey);
      if (!cached) return null;

      const parsed: ICacheEntry<IProcess[]> = JSON.parse(cached);
      return Date.now() - parsed.timestamp;
    } catch {
      return null;
    }
  }
}
