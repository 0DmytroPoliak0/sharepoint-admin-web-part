import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import AdminTools from './components/AdminTools';
import { IAdminToolsProps } from './components/IAdminToolsProps';

export default class AdminToolsWebPart extends BaseClientSideWebPart<Record<string, never>> {

  public render(): void {
    const element: React.ReactElement<IAdminToolsProps> = React.createElement(
      AdminTools,
      {
        spfxContext: { pageContext: this.context.pageContext },
        msGraphClientFactory: this.context.msGraphClientFactory,
        userLoginName: this.context.pageContext.user.loginName || ''
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
