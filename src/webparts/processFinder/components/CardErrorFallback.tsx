import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';

export const CardErrorFallback: React.FC = () => {
  return (
    <div style={{ 
      height: '100%', 
      display: 'flex', 
      alignItems: 'center', 
      justifyContent: 'center',
      padding: '8px',
      border: '1px solid var(--pf-border-color, #edebe9)',
      borderRadius: '4px'
    }}>
      <MessageBar 
        messageBarType={MessageBarType.error} 
        isMultiline={false}
        truncated={true}
      >
        Error loading card
      </MessageBar>
    </div>
  );
};
