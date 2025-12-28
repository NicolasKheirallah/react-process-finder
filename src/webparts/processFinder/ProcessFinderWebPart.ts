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
import { AppConfig } from '../../config/AppConfig';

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
        language: this.properties.language,
        enableCommandPalette: this.properties.enableCommandPalette !== false,
        enableBulkOperations: this.properties.enableBulkOperations !== false,
        enableRecentlyViewed: this.properties.enableRecentlyViewed !== false,
        enablePinnedProcesses: this.properties.enablePinnedProcesses !== false,
        defaultPageSize: this.properties.defaultPageSize || AppConfig.UI.DEFAULT_PAGE_SIZE,
        maxRecentItems: this.properties.maxRecentItems || AppConfig.UI.MAX_RECENT_ITEMS,
        defaultViewMode: this.properties.defaultViewMode || 'grid',
        defaultViewDensity: this.properties.defaultViewDensity || 'comfortable',
        gridColumns: this.properties.gridColumns || 'auto',
        primaryColor: this.properties.primaryColor || '',
        backgroundColor: this.properties.backgroundColor || '',
        cardBackgroundColor: this.properties.cardBackgroundColor || '',
        headerTextColor: this.properties.headerTextColor || '',
        categoryColorHR: this.properties.categoryColorHR || '',
        categoryColorIT: this.properties.categoryColorIT || '',
        categoryColorFinance: this.properties.categoryColorFinance || '',
        categoryColorLegal: this.properties.categoryColorLegal || '',
        categoryColorOperations: this.properties.categoryColorOperations || '',
        changelogMode: this.properties.changelogMode || 'custom',
        searchDebounceMs: this.properties.searchDebounceMs || AppConfig.SEARCH.DEBOUNCE_DELAY_MS,
        displayMode: this.displayMode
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
              groupName: strings.SetupGroupName,
              groupFields: [
                PropertyPaneProvisionButton('provisionButton', {
                  key: 'provisionButton',
                  text: strings.ProvisionButtonLabel,
                  onClick: this.provisionLists.bind(this)
                }),
                PropertyPaneProvisionButton('importButton', {
                  key: 'importButton',
                  text: strings.ImportButtonLabel,
                  onClick: this.importSampleData.bind(this)
                })
              ]
            },
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('processCatalogListName', {
                  label: strings.ProcessCatalogListNameFieldLabel,
                  value: this.properties.processCatalogListName || AppConfig.LISTS.PROCESS_CATALOG,
                  onGetErrorMessage: this.validateListName.bind(this)
                }),
                PropertyPaneTextField('processStepsListName', {
                  label: strings.ProcessStepsListNameFieldLabel,
                  value: this.properties.processStepsListName || AppConfig.LISTS.PROCESS_STEPS,
                  onGetErrorMessage: this.validateListName.bind(this)
                }),
                PropertyPaneTextField('feedbackListName', {
                  label: strings.FeedbackListNameFieldLabel,
                  value: this.properties.feedbackListName || AppConfig.LISTS.FEEDBACK,
                  onGetErrorMessage: this.validateListName.bind(this)
                }),
                PropertyPaneDropdown('defaultCategory', {
                  label: strings.DefaultCategoryFieldLabel,
                  options: [
                    { key: 'All', text: strings.OptionAll },
                    { key: 'HR', text: 'HR' },
                    { key: 'IT', text: 'IT' },
                    { key: 'Finance', text: 'Finance' },
                    { key: 'Legal', text: 'Legal' },
                    { key: 'Operations', text: 'Operations' }
                  ],
                  selectedKey: this.properties.defaultCategory || 'All'
                }),
                PropertyPaneDropdown('language', {
                  label: strings.LanguageFieldLabel,
                  options: [
                    { key: 'auto', text: strings.OptionAuto },
                    { key: 'en-us', text: strings.OptionEnglish },
                    { key: 'sv-se', text: strings.OptionSwedish }
                  ],
                  selectedKey: this.properties.language || 'auto'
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
                  value: this.properties.mostUsedThreshold || AppConfig.PROCESS.MOST_USED_THRESHOLD,
                  showValue: true
                }),
                PropertyPaneSlider('reviewAgeThreshold', {
                  label: strings.ReviewAgeThresholdFieldLabel,
                  min: 30,
                  max: 365,
                  step: 30,
                  value: this.properties.reviewAgeThreshold || AppConfig.PROCESS.DEFAULT_REVIEW_AGE_DAYS,
                  showValue: true
                }),
                PropertyPaneSlider('cacheDuration', {
                  label: strings.CacheDurationFieldLabel,
                  min: 1,
                  max: 30,
                  step: 1,
                  value: this.properties.cacheDuration || (AppConfig.CACHE.DURATION_MS / 60000), // Convert ms to mins
                  showValue: true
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
                }),
                PropertyPaneToggle('showAdminButtons', {
                  label: strings.ShowAdminButtonsFieldLabel,
                  checked: this.properties.showAdminButtons === true
                }),
                PropertyPaneToggle('enableDeepLinking', {
                  label: strings.EnableDeepLinkingFieldLabel,
                  checked: this.properties.enableDeepLinking !== false
                })
              ]
            },
            {
              groupName: strings.FeatureTogglesGroupName,
              groupFields: [
                PropertyPaneToggle('enableCommandPalette', {
                  label: strings.EnableCommandPaletteLabel,
                  checked: this.properties.enableCommandPalette !== false
                }),
                PropertyPaneToggle('enableBulkOperations', {
                  label: strings.EnableBulkOperationsLabel,
                  checked: this.properties.enableBulkOperations !== false
                }),
                PropertyPaneToggle('enableRecentlyViewed', {
                  label: strings.EnableRecentlyViewedLabel,
                  checked: this.properties.enableRecentlyViewed !== false
                }),
                PropertyPaneToggle('enablePinnedProcesses', {
                  label: strings.EnablePinnedProcessesLabel,
                  checked: this.properties.enablePinnedProcesses !== false
                }),
                PropertyPaneDropdown('changelogMode', {
                  label: 'Changelog Mode',
                  options: [
                    { key: 'custom', text: 'Custom Field (ChangeLog column)' },
                    { key: 'versionHistory', text: 'SharePoint Version History' }
                  ],
                  selectedKey: this.properties.changelogMode || 'custom'
                })
              ]
            },
            {
              groupName: strings.DisplaySettingsGroupName,
              groupFields: [
                PropertyPaneSlider('defaultPageSize', {
                  label: strings.DefaultPageSizeLabel,
                  min: 10,
                  max: 100,
                  step: 5,
                  value: this.properties.defaultPageSize || AppConfig.UI.DEFAULT_PAGE_SIZE,
                  showValue: true
                }),
                PropertyPaneSlider('maxRecentItems', {
                  label: strings.MaxRecentItemsLabel,
                  min: 3,
                  max: 10,
                  step: 1,
                  value: this.properties.maxRecentItems || AppConfig.UI.MAX_RECENT_ITEMS,
                  showValue: true
                }),
                PropertyPaneDropdown('defaultViewMode', {
                  label: strings.DefaultViewModeLabel,
                  options: [
                    { key: 'grid', text: strings.GridView },
                    { key: 'list', text: strings.ListView }
                  ],
                  selectedKey: this.properties.defaultViewMode || 'grid'
                }),
                PropertyPaneDropdown('defaultViewDensity', {
                  label: strings.DefaultViewDensityLabel,
                  options: [
                    { key: 'compact', text: strings.Compact },
                    { key: 'comfortable', text: strings.Comfortable },
                    { key: 'cozy', text: strings.Cozy }
                  ],
                  selectedKey: this.properties.defaultViewDensity || 'comfortable'
                }),
                PropertyPaneDropdown('gridColumns', {
                  label: strings.GridColumnsLabel,
                  options: [
                    { key: 'auto', text: 'Auto' },
                    { key: '1', text: '1' },
                    { key: '2', text: '2' }
                  ],
                  selectedKey: this.properties.gridColumns || 'auto'
                }),
                PropertyPaneSlider('searchDebounceMs', {
                  label: strings.SearchDebounceMsLabel,
                  min: 100,
                  max: 1000,
                  step: 50,
                  value: this.properties.searchDebounceMs || AppConfig.SEARCH.DEBOUNCE_DELAY_MS,
                  showValue: true
                })
              ]
            },
            {
              groupName: strings.ThemeColorsGroupName,
              isCollapsed: true,
              groupFields: [
                PropertyPaneTextField('primaryColor', {
                  label: strings.PrimaryColorLabel,
                  description: strings.PrimaryColorDesc,
                  placeholder: '#0078d4'
                }),
                PropertyPaneTextField('backgroundColor', {
                  label: strings.BackgroundColorLabel,
                  description: strings.BackgroundColorDesc,
                  placeholder: '#f3f2f1'
                }),
                PropertyPaneTextField('cardBackgroundColor', {
                  label: strings.CardBackgroundColorLabel,
                  description: strings.CardBackgroundColorDesc,
                  placeholder: '#ffffff'
                }),
                PropertyPaneTextField('headerTextColor', {
                  label: strings.HeaderTextColorLabel,
                  description: strings.HeaderTextColorDesc,
                  placeholder: '#323130'
                }),
                PropertyPaneTextField('categoryColorHR', {
                  label: 'HR Category Color',
                  description: 'Color for HR category badges',
                  placeholder: '#0078d4'
                }),
                PropertyPaneTextField('categoryColorIT', {
                  label: 'IT Category Color',
                  description: 'Color for IT category badges',
                  placeholder: '#107c10'
                }),
                PropertyPaneTextField('categoryColorFinance', {
                  label: 'Finance Category Color',
                  description: 'Color for Finance category badges',
                  placeholder: '#ffb900'
                }),
                PropertyPaneTextField('categoryColorLegal', {
                  label: 'Legal Category Color',
                  description: 'Color for Legal category badges',
                  placeholder: '#d13438'
                }),
                PropertyPaneTextField('categoryColorOperations', {
                  label: 'Operations Category Color',
                  description: 'Color for Operations category badges',
                  placeholder: '#8764b8'
                })
              ]
            }
          ]
        }
      ]
    };
  }
  private validateListName(value: string): string {
    if (value === null || value.trim().length === 0) {
      return 'Provide a list name';
    }
    if (value.length > 255) {
      return 'List name cannot be longer than 255 characters';
    }
    return '';
  }
}
