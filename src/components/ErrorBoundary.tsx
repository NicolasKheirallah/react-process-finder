import * as React from 'react';
import {
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Icon
} from '@fluentui/react';
import styles from './ErrorBoundary.module.scss';

interface IErrorBoundaryProps {
  children: React.ReactNode;
  fallback?: React.ReactNode;
}

interface IErrorBoundaryState {
  hasError: boolean;
  error: Error | null;
  errorInfo: React.ErrorInfo | null;
}

/**
 * Error Boundary component to catch React errors and display fallback UI
 * Prevents entire web part from crashing on unhandled errors
 */
export class ErrorBoundary extends React.Component<IErrorBoundaryProps, IErrorBoundaryState> {
  constructor(props: IErrorBoundaryProps) {
    super(props);
    this.state = {
      hasError: false,
      error: null,
      errorInfo: null
    };
  }

  static getDerivedStateFromError(error: Error): Partial<IErrorBoundaryState> {
    return { hasError: true, error };
  }

  componentDidCatch(error: Error, errorInfo: React.ErrorInfo): void {
    this.setState({ errorInfo });
    console.error('Process Finder Error:', error, errorInfo);
  }

  handleRetry = (): void => {
    this.setState({ hasError: false, error: null, errorInfo: null });
  };

  render(): React.ReactNode {
    if (this.state.hasError) {
      if (this.props.fallback) {
        return this.props.fallback;
      }

      return <ErrorFallback error={this.state.error} onRetry={this.handleRetry} />;
    }

    return this.props.children;
  }
}

interface IErrorFallbackProps {
  error: Error | null;
  onRetry: () => void;
}

const ErrorFallback: React.FC<IErrorFallbackProps> = ({ error, onRetry }) => {
  return (
    <div className={styles.errorContainer}>
      <Icon iconName="ErrorBadge" className={styles.errorIcon} />
      <MessageBar messageBarType={MessageBarType.error}>
        <strong>Something went wrong</strong>
        <div className={styles.errorMessage}>
          The Process Finder encountered an unexpected error.
        </div>
        <PrimaryButton 
          onClick={onRetry} 
          className={styles.retryButton}
        >
          Try Again
        </PrimaryButton>
      </MessageBar>
      {error && process.env.NODE_ENV === 'development' && (
        <div className={styles.errorDetails}>
          <strong>Error Details:</strong>
          <pre>{error.message}</pre>
        </div>
      )}
    </div>
  );
};

/**
 * Compact error fallback for use in cards/small components
 */
export const CardErrorFallback: React.FC = () => {
  return (
    <div className={styles.cardErrorContainer}>
      <Icon iconName="Warning" />
      <span>Unable to load</span>
    </div>
  );
};

export default ErrorBoundary;
