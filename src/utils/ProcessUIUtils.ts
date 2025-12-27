import * as React from 'react';
import { ProcessCategory } from '../models/IProcess';

export class ProcessUIUtils {
  /**
   * Get Fluent UI badge color for a process category
   * This is the canonical implementation - use this throughout the app
   */
  public static getCategoryColor(category: ProcessCategory): 'brand' | 'danger' | 'important' | 'informative' | 'success' | 'warning' {
    const colors: Record<string, 'brand' | 'danger' | 'important' | 'informative' | 'success' | 'warning'> = {
      [ProcessCategory.HR]: 'brand',
      [ProcessCategory.IT]: 'informative',
      [ProcessCategory.Finance]: 'success',
      [ProcessCategory.Legal]: 'important',
      [ProcessCategory.Operations]: 'warning',
      [ProcessCategory.All]: 'brand'
    };
    return colors[category] || 'brand';
  }

  public static highlightText(text: string, searchQuery: string, highlightClassName: string): React.ReactNode {
    if (!searchQuery?.trim()) return text;
  
    const terms = searchQuery.toLowerCase().trim().split(' ').filter(t => t.length > 0);
    let result: React.ReactNode[] = [text];
  
    terms.forEach(term => {
      result = result.flatMap(part => {
        if (typeof part !== 'string') return part;
  
        const regex = new RegExp(`(${term})`, 'gi');
        const parts = part.split(regex);
  
        return parts.map((p, i) =>
          regex.test(p) ? React.createElement('span', { key: i, className: highlightClassName }, p) : p
        );
      });
    });
  
    return result;
  }
}
