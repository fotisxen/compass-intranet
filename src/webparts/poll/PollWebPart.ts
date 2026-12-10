import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';

import Poll from './components/Poll';

// The yellow "Poll" bar. Polls themselves are rows of the "Compass Polls" list,
// so there is nothing to configure on the web part.
export default class PollWebPart extends BaseClientSideWebPart<Record<string, never>> {

  public render(): void {
    ReactDom.render(React.createElement(Poll, {
      spHttpClient: this.context.spHttpClient,
      siteUrl: this.context.pageContext.web.absoluteUrl,
      isEditMode: this.displayMode === DisplayMode.Edit,
      canManageLists: this.context.pageContext.web.permissions.hasPermission(SPPermission.manageLists)
    }), this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Polls are added in the "Compass Polls" list (links appear under the web part while editing the page).' },
        groups: []
      }]
    };
  }
}
