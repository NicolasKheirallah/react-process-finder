import { useState } from 'react';
import { IProcess } from '../../../models/IProcess';
import { OneDrivePreferencesService } from '../../../services/OneDrivePreferencesService';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export const useProcessSelection = (
    context: WebPartContext, 
    processes: IProcess[],
    onSelectionChange?: (process: IProcess | null) => void
) => {
    const [selectedProcess, setSelectedProcess] = useState<IProcess | null>(null);
    const [bulkSelectionMode, setBulkSelectionMode] = useState(false);
    const [selectedProcessIds, setSelectedProcessIds] = useState<number[]>([]);
    
    // We also manage share dialog and process to share here as it relates to selection/action on a process
    const [isShareDialogOpen, setIsShareDialogOpen] = useState(false);
    const [processToShare, setProcessToShare] = useState<IProcess | null>(null);

    const actions = {
        setSelectedProcess: (process: IProcess | null) => {
            setSelectedProcess(process);
            if (process) {
                // Track recently viewed when selected
                OneDrivePreferencesService.addRecentlyViewed(context, process.id).catch(console.error);
            }
            if (onSelectionChange) onSelectionChange(process);
        },

        toggleBulkSelectionMode: () => {
            setBulkSelectionMode(prev => !prev);
            // Clear selection when exiting bulk mode
            if (bulkSelectionMode) {
                setSelectedProcessIds([]);
            }
        },

        handleProcessCheckboxChange: (processId: number, checked: boolean) => {
            setSelectedProcessIds(prev => 
                checked 
                    ? [...prev, processId] 
                    : prev.filter(id => id !== processId)
            );
        },

        handleSelectAll: (filteredProcesses: IProcess[]) => {
            setSelectedProcessIds(filteredProcesses.map(p => p.id));
        },

        handleDeselectAll: () => {
            setSelectedProcessIds([]);
        },

        handleShareLink: (process: IProcess, e: React.MouseEvent) => {
            e.stopPropagation();
            setProcessToShare(process);
            setIsShareDialogOpen(true);
        },
        
        setIsShareDialogOpen,
        setProcessToShare
    };

    return { 
        selectionState: { 
            selectedProcess, 
            bulkSelectionMode, 
            selectedProcessIds,
            isShareDialogOpen,
            processToShare
        }, 
        selectionActions: actions 
    };
};
