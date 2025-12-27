import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react';
import styles from './ToastUtils.module.scss';

// Simple toast notification utility using MessageBar for v8
// Uses a simple context-based approach without v9 Toaster

interface IToastMessage {
  id: string;
  title: string;
  message?: string;
  intent: 'success' | 'error' | 'warning' | 'info';
}

// Global toast store for simple implementation
let toastListeners: ((msg: IToastMessage) => void)[] = [];

export class ToastUtils {
  public static showToast(
    title: string,
    message?: string,
    intent: 'success' | 'error' | 'warning' | 'info' = 'success'
  ): void {
    const toastMessage: IToastMessage = {
      id: Date.now().toString(),
      title,
      message,
      intent
    };
    toastListeners.forEach(listener => listener(toastMessage));
  }

  public static success(title: string, message?: string): void {
    this.showToast(title, message, 'success');
  }

  public static error(title: string, message?: string): void {
    this.showToast(title, message, 'error');
  }

  public static warning(title: string, message?: string): void {
    this.showToast(title, message, 'warning');
  }

  public static info(title: string, message?: string): void {
    this.showToast(title, message, 'info');
  }
}



export const ToastProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [toasts, setToasts] = React.useState<IToastMessage[]>([]);

  React.useEffect(() => {
    const handleToast = (msg: IToastMessage): void => {
      setToasts(prev => [...prev, msg]);
      
      // Auto-dismiss after 3 seconds
      setTimeout(() => {
        setToasts(prev => prev.filter(t => t.id !== msg.id));
      }, 3000);
    };

    toastListeners.push(handleToast);
    return () => {
      toastListeners = toastListeners.filter(l => l !== handleToast);
    };
  }, []);

  const getMessageBarType = (intent: string): MessageBarType => {
    switch (intent) {
      case 'success': return MessageBarType.success;
      case 'error': return MessageBarType.error;
      case 'warning': return MessageBarType.warning;
      case 'info': return MessageBarType.info;
      default: return MessageBarType.info;
    }
  };

  const dismissToast = (id: string): void => {
    setToasts(prev => prev.filter(t => t.id !== id));
  };

  return (
    <>
      {children}
      <div className={styles.toastContainer}>
        {toasts.map(toast => (
          <MessageBar
            key={toast.id}
            messageBarType={getMessageBarType(toast.intent)}
            onDismiss={() => dismissToast(toast.id)}
            className={styles.toast}
          >
            <strong>{toast.title}</strong>
            {toast.message && <div>{toast.message}</div>}
          </MessageBar>
        ))}
      </div>
    </>
  );
};
