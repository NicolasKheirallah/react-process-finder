import { WebPartContext } from '@microsoft/sp-webpart-base';
import { DisplayMode } from '@microsoft/sp-core-library';
import { IProcessFinderWebPartProps } from '../IProcessFinderWebPartProps';

export interface IProcessFinderProps extends IProcessFinderWebPartProps {
  context: WebPartContext;
  displayMode: DisplayMode;
}
