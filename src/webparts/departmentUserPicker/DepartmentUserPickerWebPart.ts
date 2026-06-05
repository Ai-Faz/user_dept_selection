import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { MSGraphClient } from '@microsoft/sp-http';

import DepartmentUserPicker from './components/DepartmentUserPicker';
import { IDepartmentUserPickerProps } from './components/IDepartmentUserPickerProps';

export default class DepartmentUserPickerWebPart
  extends BaseClientSideWebPart<{}> {

  public async render(): Promise<void> {

    const graphClient: MSGraphClient =
      await this.context.msGraphClientFactory.getClient();

    const element: React.ReactElement<IDepartmentUserPickerProps> =
      React.createElement(
        DepartmentUserPicker,
        {
          graphClient,
          context: this.context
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
}