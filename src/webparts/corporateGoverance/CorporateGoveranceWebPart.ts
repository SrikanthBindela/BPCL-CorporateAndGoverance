import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';

import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import CorporateGoverance from './components/CorporateGoverance';
import { ICorporateGoveranceProps } from './components/ICorporateGoveranceProps';

import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/attachments';

export interface ICorporateGoveranceWebPartProps {
  description: string;
}

export default class CorporateGoveranceWebPart extends BaseClientSideWebPart<ICorporateGoveranceWebPartProps> {
private _isDarkTheme: boolean = false;
private _environmentMessage: string = '';
// eslint-disable-next-line @typescript-eslint/no-explicit-any
private _sp: any; // PnP instance
// =====================================================
// INIT
// =====================================================
protected onInit(): Promise<void> {
return super.onInit().then(_ => {
// ---- Setup PnP with SPFx Context ----
this._sp = spfi().using(SPFx(this.context));

});
}

  public render(): void {
    const element: React.ReactElement<ICorporateGoveranceProps> = React.createElement(
      CorporateGoverance,
      {
        description: this.properties.description,
isDarkTheme: this._isDarkTheme,
environmentMessage: this._environmentMessage,
hasTeamsContext: !!this.context.sdks.microsoftTeams,
userDisplayName: this.context.pageContext.user.displayName,
       sp: this._sp,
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


