import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  IPropertyPaneField,
  PropertyPaneFieldType
} from '@microsoft/sp-property-pane';
import { IProvisioningResult } from '../../../models/IProvisioningResult';

export interface IPropertyPaneProvisionButtonProps {
  key: string;
  text: string;
  disabled?: boolean;
  onClick: () => Promise<IProvisioningResult>;
}

export interface IPropertyPaneProvisionButtonInternalProps extends IPropertyPaneProvisionButtonProps {
  onRender: (elem: HTMLElement) => void;
  onDispose: (elem: HTMLElement) => void;
}

class PropertyPaneProvisionButtonClass implements IPropertyPaneField<IPropertyPaneProvisionButtonProps> {
  public type: PropertyPaneFieldType = PropertyPaneFieldType.Custom;
  public targetProperty: string;
  public properties: IPropertyPaneProvisionButtonInternalProps;
  private elem: HTMLElement | undefined;

  constructor(targetProperty: string, properties: IPropertyPaneProvisionButtonProps) {
    this.targetProperty = targetProperty;
    this.properties = {
      key: properties.key,
      text: properties.text,
      disabled: properties.disabled || false,
      onClick: properties.onClick,
      onRender: this.onRender.bind(this),
      onDispose: this.onDispose.bind(this)
    };
  }

  public render(): void {
    if (!this.elem) {
      return;
    }

    this.onRender(this.elem);
  }

  private onDispose(element: HTMLElement): void {
    ReactDom.unmountComponentAtNode(element);
  }

  private onRender(elem: HTMLElement): void {
    if (!this.elem) {
      this.elem = elem;
    }

    const element = React.createElement(PropertyPaneProvisionButtonComponent, {
      text: this.properties.text,
      disabled: this.properties.disabled,
      onClick: this.properties.onClick
    });

    ReactDom.render(element, elem);
  }
}

interface IPropertyPaneProvisionButtonComponentProps {
  text: string;
  disabled?: boolean;
  onClick: () => Promise<IProvisioningResult>;
}

interface IPropertyPaneProvisionButtonComponentState {
  isProvisioning: boolean;
  message: string;
  messageType: 'info' | 'success' | 'error' | null;
  details: string[];
}

class PropertyPaneProvisionButtonComponent extends React.Component<
  IPropertyPaneProvisionButtonComponentProps,
  IPropertyPaneProvisionButtonComponentState
> {
  constructor(props: IPropertyPaneProvisionButtonComponentProps) {
    super(props);

    this.state = {
      isProvisioning: false,
      message: '',
      messageType: null,
      details: []
    };
  }

  private handleClick = async (): Promise<void> => {
    this.setState({
      isProvisioning: true,
      message: 'Provisioning lists...',
      messageType: 'info',
      details: []
    });

    try {
      const result = await this.props.onClick();

      this.setState({
        isProvisioning: false,
        message: result.message,
        messageType: result.success ? 'success' : 'error',
        details: result.details || []
      });

      // Clear success message after 10 seconds
      if (result.success) {
        setTimeout(() => {
          this.setState({ message: '', messageType: null, details: [] });
        }, 10000);
      }
    } catch (error) {
      this.setState({
        isProvisioning: false,
        message: `Error: ${error.message}`,
        messageType: 'error',
        details: []
      });
    }
  };

  public render(): React.ReactElement {
    const { text, disabled } = this.props;
    const { isProvisioning, message, messageType, details } = this.state;

    const buttonStyle: React.CSSProperties = {
      padding: '8px 16px',
      fontSize: '14px',
      fontWeight: 600,
      backgroundColor: '#0078d4',
      color: 'white',
      border: 'none',
      borderRadius: '2px',
      cursor: disabled || isProvisioning ? 'not-allowed' : 'pointer',
      opacity: disabled || isProvisioning ? 0.6 : 1,
      marginBottom: '12px',
      width: '100%'
    };

    const containerStyle: React.CSSProperties = {
      marginTop: '8px'
    };

    const messageStyle: React.CSSProperties = {
      padding: '8px 12px',
      marginTop: '8px',
      borderRadius: '2px',
      fontSize: '13px',
      backgroundColor:
        messageType === 'success' ? '#dff6dd' :
        messageType === 'error' ? '#fde7e9' :
        '#e1f5fe',
      color:
        messageType === 'success' ? '#107c10' :
        messageType === 'error' ? '#a80000' :
        '#014361',
      border: `1px solid ${
        messageType === 'success' ? '#107c10' :
        messageType === 'error' ? '#a80000' :
        '#0078d4'
      }`
    };

    const detailsStyle: React.CSSProperties = {
      marginTop: '8px',
      fontSize: '12px',
      listStyleType: 'none',
      paddingLeft: '0'
    };

    return React.createElement(
      'div',
      { style: containerStyle },
      [
        React.createElement(
          'button',
          {
            key: 'button',
            style: buttonStyle,
            disabled: disabled || isProvisioning,
            onClick: this.handleClick
          },
          isProvisioning ? 'Provisioning...' : text
        ),
        message &&
          React.createElement(
            'div',
            { key: 'message', style: messageStyle },
            [
              React.createElement('div', { key: 'msgtext' }, message),
              details.length > 0 &&
                React.createElement(
                  'ul',
                  { key: 'details', style: detailsStyle },
                  details.map((detail, index) =>
                    React.createElement('li', { key: index }, detail)
                  )
                )
            ]
          )
      ]
    );
  }
}

export function PropertyPaneProvisionButton(
  targetProperty: string,
  properties: IPropertyPaneProvisionButtonProps
): IPropertyPaneField<IPropertyPaneProvisionButtonProps> {
  return new PropertyPaneProvisionButtonClass(targetProperty, properties);
}
