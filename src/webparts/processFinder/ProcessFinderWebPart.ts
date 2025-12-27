import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneSlider,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'ProcessFinderWebPartStrings';
import { ProcessFinder } from './components/ProcessFinder';
import { IProcessFinderProps } from './components/IProcessFinderProps';
import { IProcessFinderWebPartProps } from './IProcessFinderWebPartProps';
import { ProcessCategory } from '../../models/IProcess';
import { PropertyPaneProvisionButton } from './controls/PropertyPaneProvisionButton';
import { GraphListProvisioningService, IProvisioningResult } from '../../services/GraphListProvisioningService';
import { GraphDataImportService } from '../../services/GraphDataImportService';

export default class ProcessFinderWebPart extends BaseClientSideWebPart<IProcessFinderWebPartProps> {

  private async provisionLists(): Promise<IProvisioningResult> {
    const provisioningService = new GraphListProvisioningService(this.context);
    return await provisioningService.provisionLists();
  }

  private async importSampleData(): Promise<IProvisioningResult> {
    const importService = new GraphDataImportService(this.context);
    return await importService.importDemoData();
  }

  public render(): void {
    const element: React.ReactElement<IProcessFinderProps> = React.createElement(
      ProcessFinder,
      {
        context: this.context,
        processCatalogListName: this.properties.processCatalogListName,
        processStepsListName: this.properties.processStepsListName,
        feedbackListName: this.properties.feedbackListName,
        defaultCategory: this.properties.defaultCategory as ProcessCategory,
        mostUsedThreshold: this.properties.mostUsedThreshold,
        showUsageMetrics: this.properties.showUsageMetrics,
        showFavorites: this.properties.showFavorites,
        showAdminButtons: this.properties.showAdminButtons,
        reviewAgeThreshold: this.properties.reviewAgeThreshold,
        enableFeedback: this.properties.enableFeedback,
        enableDeepLinking: this.properties.enableDeepLinking,
        cacheDuration: this.properties.cacheDuration,
        language: this.properties.language
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: 'Setup',
              groupFields: [
                PropertyPaneProvisionButton('provisionButton', {
                  key: 'provisionButton',
                  text: 'Generate SharePoint Lists',
                  onClick: this.provisionLists.bind(this)
                }),
                PropertyPaneProvisionButton('importButton', {
                  key: 'importButton',
                  text: 'Import Sample Data',
                  onClick: this.importSampleData.bind(this)
                })
              ]
            },
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('processCatalogListName', {
                  label: strings.ProcessCatalogListNameFieldLabel,
                  value: this.properties.processCatalogListName || 'ProcessCatalog'
                }),
                PropertyPaneTextField('processStepsListName', {
                  label: strings.ProcessStepsListNameFieldLabel,
                  value: this.properties.processStepsListName || 'ProcessSteps'
                }),
                PropertyPaneTextField('feedbackListName', {
                  label: strings.FeedbackListNameFieldLabel,
                  value: this.properties.feedbackListName || 'ProcessFeedback'
                }),
                PropertyPaneDropdown('defaultCategory', {
                  label: strings.DefaultCategoryFieldLabel,
                  options: [
                    { key: 'All', text: 'All' },
                    { key: 'HR', text: 'HR' },
                    { key: 'IT', text: 'IT' },
                    { key: 'Finance', text: 'Finance' },
                    { key: 'Legal', text: 'Legal' },
                    { key: 'Operations', text: 'Operations' }
                  ],
                  selectedKey: this.properties.defaultCategory || 'All'
                }),
                PropertyPaneToggle('showUsageMetrics', {
                  label: strings.ShowUsageMetricsFieldLabel,
                  checked: this.properties.showUsageMetrics !== false
                }),
                PropertyPaneToggle('showFavorites', {
                  label: strings.ShowFavoritesFieldLabel,
                  checked: this.properties.showFavorites !== false
                }),
                PropertyPaneToggle('enableFeedback', {
                  label: strings.EnableFeedbackFieldLabel,
                  checked: this.properties.enableFeedback !== false
                })
              ]
            },
            {
              groupName: strings.AdvancedGroupName,
              groupFields: [
                PropertyPaneSlider('mostUsedThreshold', {
                  label: strings.MostUsedThresholdFieldLabel,
                  min: 10,
                  max: 500,
                  step: 10,
                  value: this.properties.mostUsedThreshold || 100,
                  showValue: true
                }),
                PropertyPaneSlider('reviewAgeThreshold', {
                  label: strings.ReviewAgeThresholdFieldLabel,
                  min: 30,
                  max: 365,
                  step: 30,
                  value: this.properties.reviewAgeThreshold || 180,
                  showValue: true
                }),
                PropertyPaneSlider('cacheDuration', {
                  label: strings.CacheDurationFieldLabel,
                  min: 1,
                  max: 30,
                  step: 1,
                  value: this.properties.cacheDuration || 5,
                  showValue: true
                }),
                PropertyPaneToggle('showAdminButtons', {
                  label: strings.ShowAdminButtonsFieldLabel,
                  checked: this.properties.showAdminButtons === true
                }),
                PropertyPaneToggle('enableDeepLinking', {
                  label: strings.EnableDeepLinkingFieldLabel,
                  checked: this.properties.enableDeepLinking !== false
                }),
                PropertyPaneDropdown('language', {
                  label: strings.LanguageFieldLabel,
                  options: [
                    { key: 'auto', text: 'Auto-detect' },
                    { key: 'en-us', text: 'English' },
                    { key: 'sv-se', text: 'Svenska' }
                  ],
                  selectedKey: this.properties.language || 'auto'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
