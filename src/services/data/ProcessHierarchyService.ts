/**
 * Process Hierarchy Service
 * Handles building and managing parent-child relationships between processes
 */
import { IProcess } from '../../models/IProcess';

export class ProcessHierarchyService {
  /**
   * Build parent-child hierarchy from flat process list
   * Populates subProcesses array on parent processes
   */
  public buildHierarchy(processes: IProcess[]): IProcess[] {
    // Create a map for quick lookup
    const processMap = new Map<number, IProcess>();
    processes.forEach(p => processMap.set(p.id, { ...p, subProcesses: [] }));

    // Build hierarchy by linking children to parents
    const rootProcesses: IProcess[] = [];

    processMap.forEach(process => {
      if (process.parentId && processMap.has(process.parentId)) {
        const parent = processMap.get(process.parentId)!;
        if (!parent.subProcesses) parent.subProcesses = [];
        parent.subProcesses.push(process);
      } else {
        rootProcesses.push(process);
      }
    });

    return rootProcesses;
  }

  /**
   * Flatten a hierarchical process list back to a flat array
   * Useful for search/filter operations that need all processes
   */
  public flattenHierarchy(processes: IProcess[]): IProcess[] {
    const result: IProcess[] = [];

    const flatten = (processList: IProcess[]): void => {
      for (const process of processList) {
        result.push(process);
        if (process.subProcesses && process.subProcesses.length > 0) {
          flatten(process.subProcesses);
        }
      }
    };

    flatten(processes);
    return result;
  }

  /**
   * Get the parent process of a given process
   */
  public getParentProcess(process: IProcess, allProcesses: IProcess[]): IProcess | undefined {
    if (!process.parentId) return undefined;
    return allProcesses.find(p => p.id === process.parentId);
  }

  /**
   * Get all sub-processes for a given process ID
   */
  public getSubProcesses(processId: number, allProcesses: IProcess[]): IProcess[] {
    return allProcesses.filter(p => p.parentId === processId);
  }

  /**
   * Get the full ancestry chain (breadcrumbs) for a process
   */
  public getAncestryChain(process: IProcess, allProcesses: IProcess[]): IProcess[] {
    const chain: IProcess[] = [];
    let current: IProcess | undefined = process;

    while (current?.parentId) {
      const parent = allProcesses.find(p => p.id === current!.parentId);
      if (parent) {
        chain.unshift(parent);
        current = parent;
      } else {
        break;
      }
    }

    return chain;
  }

  /**
   * Get the depth level of a process in the hierarchy (0 = root)
   */
  public getDepth(process: IProcess, allProcesses: IProcess[]): number {
    let depth = 0;
    let current: IProcess | undefined = process;

    while (current?.parentId) {
      depth++;
      current = allProcesses.find(p => p.id === current!.parentId);
    }

    return depth;
  }

  /**
   * Check if a process has any sub-processes
   */
  public hasChildren(processId: number, allProcesses: IProcess[]): boolean {
    return allProcesses.some(p => p.parentId === processId);
  }

  /**
   * Get all descendant processes (children, grandchildren, etc.)
   */
  public getAllDescendants(processId: number, allProcesses: IProcess[]): IProcess[] {
    const descendants: IProcess[] = [];
    const queue = allProcesses.filter(p => p.parentId === processId);
    const visited = new Set<number>();

    while (queue.length > 0) {
      const process = queue.shift()!;
      if (visited.has(process.id)) continue;
      visited.add(process.id);

      descendants.push(process);
      const children = allProcesses.filter(p => p.parentId === process.id);
      queue.push(...children);
    }

    return descendants;
  }
}
