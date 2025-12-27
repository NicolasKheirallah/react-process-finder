import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IProcessFinderWebPartProps } from '../IProcessFinderWebPartProps';

export interface IProcessFinderProps extends IProcessFinderWebPartProps {
  context: WebPartContext;
}
