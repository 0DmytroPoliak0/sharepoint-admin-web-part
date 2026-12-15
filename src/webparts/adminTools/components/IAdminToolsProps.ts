import type { ISPFXContext } from '@pnp/sp/behaviors/spfx';
import type { MSGraphClientFactory } from '@microsoft/sp-http';

export interface IAdminToolsProps {
  /**
   * Minimal SPFx context used by PnPjs for authenticated SharePoint requests.
   */
  spfxContext: ISPFXContext;

  /** Authenticated Microsoft Graph client factory provided by SPFx. */
  msGraphClientFactory: MSGraphClientFactory;

  /** SharePoint login name of the current user (used for Owners group membership checks). */
  userLoginName: string;
}
