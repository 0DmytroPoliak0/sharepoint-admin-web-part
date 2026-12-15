import * as React from 'react';
import styles from './AdminTools.module.scss';
import type { IAdminToolsProps } from './IAdminToolsProps';
import { spfi, type SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp/behaviors/spfx';
import '@pnp/sp/content-types';
import '@pnp/sp/fields';
import '@pnp/sp/lists';
import { PermissionKind } from '@pnp/sp/security';
import '@pnp/sp/site-groups';
import '@pnp/sp/site-users';
import '@pnp/sp/views';
import '@pnp/sp/webs';
import type { IList, IListInfo } from '@pnp/sp/lists';
import type { IView } from '@pnp/sp/views';


type StatusType = 'error' | 'success' | 'info';

interface IPanelStatus {
  type: StatusType;
  message: string;
}

interface IAdminToolsState {
  canCreateLists: boolean;
  canManagePermissions: boolean;
  targetSiteUrl: string;
  targetSiteTitle: string;
  isConnected: boolean;
  connectionStatus?: IPanelStatus;
  docLibraryTitle: string;
  contactListTitle: string;
  isBusy: boolean;
  busyMessage?: string;
  docStatus?: IPanelStatus;
  contactStatus?: IPanelStatus;
}

interface IProvisioningPermissions {
  canCreateLists: boolean;
  canManagePermissions: boolean;
}

interface IGraphSite {
  id?: string;
}

interface IGraphContentType {
  id?: string;
  name?: string;
}

interface IGraphContentTypeCollection {
  value?: IGraphContentType[];
  '@odata.nextLink'?: string;
}

const CONTACT_CONTENT_TYPE_NAME = 'FH Pulse Contact List';
const TITLE_FIELD_ID = 'fa564e0f-0c70-4ab9-b863-0177e6ddd247';
const CONTACT_FIELDS = {
  supportArea: 'FHPulseContactListSupportArea',
  group: 'FHPulseContactListGroup',
  person: 'FHPulseContactListPerson',
  jobTitle: 'FHPulseContactListJobTitle',
  email: 'FHPulseContactListEmail',
  workPhone: 'FHPulseContactListWorkPhone',
  mobile: 'FHPulseContactListMobile',
  teamsCall: 'FHPulseContactListTeamsCall',
  teamsChat: 'FHPulseContactListTeamsChat'
} as const;
const CONTACT_FIELD_INTERNAL_NAMES: readonly string[] = [
  CONTACT_FIELDS.supportArea,
  CONTACT_FIELDS.group,
  CONTACT_FIELDS.person,
  CONTACT_FIELDS.jobTitle,
  CONTACT_FIELDS.email,
  CONTACT_FIELDS.workPhone,
  CONTACT_FIELDS.mobile,
  CONTACT_FIELDS.teamsCall,
  CONTACT_FIELDS.teamsChat
];
const DOCUMENT_CONTENT_TYPE_NAME = 'FH Pulse document';
const DOCUMENT_LINK_CONTENT_TYPE_NAME = 'FH Pulse link to document';
const DOCUMENT_TOPIC_FIELD = 'FHPulseTopic';
const DOCUMENT_CATEGORY_FIELD = 'FHPulseDocumentCategory';
const DOCUMENT_VIEW_FIELDS = {
  typeIcon: 'DocIcon',
  nameWithEditMenu: 'LinkFilename',
  nameForSorting: 'FileLeafRef',
  modified: 'Modified',
  modifiedBy: 'Editor',
  contentType: 'ContentType'
} as const;
const DOCUMENT_CONTRIBUTOR_GROUP_SUFFIX = 'FH document library contributors';
const DOCUMENT_CONTRIBUTOR_PERMISSION_LEVEL = 'document library contributors access';

interface IListFieldInfo {
  Title: string;
  InternalName: string;
  Hidden?: boolean;
  TypeAsString?: string;
}

interface IContactViewDefinition {
  viewTitle: string;
  viewUrlName?: string;
  defaultView: boolean;
  groupBy?: string;
  orderBy: string[];
  viewFields: string[];
  countField?: string;
}

export default class AdminTools extends React.Component<IAdminToolsProps, IAdminToolsState> {
  public state: IAdminToolsState = {
    canCreateLists: false,
    canManagePermissions: false,
    targetSiteUrl: '',
    targetSiteTitle: '',
    isConnected: false,
    docLibraryTitle: '',
    contactListTitle: '',
    isBusy: false
  };

  private _getSp(targetSiteUrl?: string): SPFI {
    // PnPjs uses the current SPFx digest while allowing requests to another web
    // in the same tenant. Cross-tenant URLs are rejected before this is called.
    const baseUrl = (targetSiteUrl || '').trim();
    if (baseUrl) {
      return spfi(baseUrl).using(SPFx(this.props.spfxContext));
    }
    return spfi().using(SPFx(this.props.spfxContext));
  }

  private _escapeODataString(value: string): string {
    // OData uses single quotes for strings; embedded quotes are escaped by doubling them.
    return value.replace(/'/g, "''");
  }

  private _errorMessage(error: unknown, fallback: string): string {
    return error instanceof Error && error.message ? error.message : fallback;
  }

  private async _listExists(sp: SPFI, title: string): Promise<boolean> {
    const escaped = this._escapeODataString(title);
    const results: Array<{ Id?: string; Title?: string }> = await sp.web.lists
      .filter(`Title eq '${escaped}'`)
      .top(1)
      .select('Id', 'Title')();
    return (results || []).length > 0;
  }

  private async _pullContentTypeFromHub(contentTypeName: string): Promise<void> {
    const normalize = (value: string): string =>
      (value || '')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();

    const targetSiteUrl = new URL(this.state.targetSiteUrl);
    const sitePath = targetSiteUrl.pathname.replace(/\/+$/, '') || '/';
    const graphClient = await this.props.msGraphClientFactory.getClient('3');

    const graphSite: IGraphSite = await graphClient
      .api(`/sites/${targetSiteUrl.hostname}:${sitePath}`)
      .select('id')
      .get();

    if (!graphSite.id) {
      throw new Error('Microsoft Graph could not resolve the target site.');
    }

    let nextRequest: string | undefined =
      `/sites/${graphSite.id}/contentTypes/getCompatibleHubContentTypes?$select=id,name`;
    let hubContentType: IGraphContentType | undefined;

    while (nextRequest && !hubContentType) {
      const response = await graphClient
        .api(nextRequest)
        .get() as IGraphContentTypeCollection;

      hubContentType = (response.value || []).find((contentType) =>
        normalize(contentType.name || '') === normalize(contentTypeName)
      );

      nextRequest = response['@odata.nextLink'];
    }

    if (!hubContentType?.id) {
      throw new Error(
        `Published content type "${contentTypeName}" was not found in the Content Type Hub.`
      );
    }

    await graphClient
      .api(`/sites/${graphSite.id}/contentTypes/addCopyFromContentTypeHub`)
      .post({ contentTypeId: hubContentType.id });
  }

  private async _getContentTypeStringId(sp: SPFI, contentTypeName: string): Promise<string> {
    const normalize = (value: string): string =>
      (value || '')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();

    const target = normalize(contentTypeName);

    // Fast path: direct OData filter by exact name.
    try {
      const escaped = this._escapeODataString(contentTypeName);
      const exactResults: Array<{ StringId?: string; Name?: string }> = await sp.web.contentTypes
        .filter(`Name eq '${escaped}'`)
        .top(5)
        .select('Name', 'StringId')();

      const exactMatch = (exactResults || []).find((ct) => normalize(ct.Name || '') === target);
      if (exactMatch?.StringId) {
        return exactMatch.StringId;
      }
    } catch {
      // fall through to full enumeration
    }

    // Fallback path: enumerate and match by normalized name.
    const allContentTypes: Array<{ Name?: string; StringId?: string }> = await sp.web.contentTypes
      .top(500)
      .select('Name', 'StringId')();

    const direct = (allContentTypes || []).find((ct) => normalize(ct.Name || '') === target);
    if (direct?.StringId) {
      return direct.StringId;
    }

    // The content type is published in the hub but has not reached this site yet.
    await this._pullContentTypeFromHub(contentTypeName);

    // SharePoint might complete the pull synchronously or in the background.
    for (let attempt = 0; attempt < 15; attempt++) {
      const escaped = this._escapeODataString(contentTypeName);
      const syncedResults: Array<{ StringId?: string; Name?: string }> =
        await sp.web.contentTypes
          .filter(`Name eq '${escaped}'`)
          .top(5)
          .select('Name', 'StringId')();

      const syncedMatch = (syncedResults || []).find((ct) =>
        normalize(ct.Name || '') === target
      );

      if (syncedMatch?.StringId) {
        return syncedMatch.StringId;
      }

      if (attempt < 14) {
        await this._delay(2000);
      }
    }

    throw new Error(
      `SharePoint started syncing "${contentTypeName}" from the Content Type Hub, ` +
      'but it is not available on the target site yet. Wait a few minutes and try again.'
    );
  }

  private async _verifyListContentTypes(
    list: IList,
    expected: Array<{ name: string; siteContentTypeId: string }>
  ): Promise<void> {
    let missing = expected;
    for (let attempt = 0; attempt < 5; attempt++) {
      const boundContentTypes: Array<{ Name?: string; StringId?: string }> = await list.contentTypes
        .select('Name', 'StringId')
        .top(100)();

      missing = expected.filter((required) =>
        !(boundContentTypes || []).some((bound) =>
          (bound.StringId || '').toLowerCase().startsWith(required.siteContentTypeId.toLowerCase())
        )
      );
      if (missing.length === 0) {
        return;
      }
      if (attempt < 4) {
        await this._delay(1000);
      }
    }

    throw new Error(
      `The following content types were not bound to the new list/library: ` +
      `${missing.map((item) => item.name).join(', ')}.`
    );
  }

  private async _validateContactContentTypeContract(
    list: IList,
    siteContentTypeId: string
  ): Promise<void> {
    const contentTypes: Array<{ Name?: string; StringId?: string }> = await list.contentTypes
      .select('Name', 'StringId')
      .top(100)();
    const contactContentType = (contentTypes || []).find((contentType) =>
      (contentType.Name || '').trim().toLowerCase() === CONTACT_CONTENT_TYPE_NAME.toLowerCase() &&
      (contentType.StringId || '').toLowerCase().startsWith(siteContentTypeId.toLowerCase())
    );

    if (!contactContentType?.StringId) {
      throw new Error(`The bound "${CONTACT_CONTENT_TYPE_NAME}" content type could not be resolved.`);
    }

    // Required/Hidden belong to the content type's field link. Validate Jen's
    // shared contract instead of overriding the Title field on each new list.
    const titleLink: { Hidden?: boolean; Required?: boolean } = await list.contentTypes
      .getById(contactContentType.StringId)
      .fieldLinks
      .getById(TITLE_FIELD_ID)
      .select('Hidden', 'Required')();

    if (titleLink.Hidden !== true || titleLink.Required === true) {
      throw new Error(
        `The site content type "${CONTACT_CONTENT_TYPE_NAME}" must define Title as Hidden and Optional. ` +
        'Update the shared content type rather than overriding the list field.'
      );
    }
  }

  // private async _safeAddViewField(view: IView, fieldInternalName: string): Promise<void> {
  //   try {
  //     await view.fields.add(fieldInternalName);
  //   } catch {
  //     // Ignore if field is already present or cannot be added.
  //   }
  // }

  private async _delay(ms: number): Promise<void> {
    await new Promise((resolve) => setTimeout(resolve, ms));
  }

  private async _resolveRequiredListFields(
    list: IList,
    requiredInternalNames: readonly string[],
    retries: number = 6,
    delayMs: number = 1000
  ): Promise<Record<string, IListFieldInfo>> {
    let lastFields: IListFieldInfo[] = [];

    for (let attempt = 0; attempt < retries; attempt++) {
      const fields: IListFieldInfo[] = await list.fields
        .select('Title', 'InternalName', 'Hidden', 'TypeAsString')
        .top(500)();
      lastFields = fields || [];

      const resolved: Record<string, IListFieldInfo> = {};
      for (const requiredName of requiredInternalNames) {
        const match = lastFields.find(
          (field) => field.InternalName.toLowerCase() === requiredName.toLowerCase()
        );
        if (match) {
          resolved[requiredName] = match;
        }
      }

      const missing = requiredInternalNames.filter((name) => !resolved[name]);
      if (missing.length === 0) {
        return resolved;
      }

      if (attempt < retries - 1) {
        await this._delay(delayMs);
      }
    }

    const unresolved = requiredInternalNames.filter(
      (requiredName) => !lastFields.some(
        (field) => field.InternalName.toLowerCase() === requiredName.toLowerCase()
      )
    );
    const available = lastFields
      .map((field) => `${field.Title || '(no title)'} [${field.InternalName || '(no internal name)'}]`)
      .slice(0, 30)
      .join(', ');

    throw new Error(
      `Required ${CONTACT_CONTENT_TYPE_NAME} columns were not added to the list: ` +
      `${unresolved.join(', ')}. Available fields (first 30): ${available}`
    );
  }

  private async _resolveListFieldInternalName(
    list: IList,
    options: {
      preferredInternalName?: string;
      fallbackDisplayNames?: string[];
      retries?: number;
      delayMs?: number;
    }
  ): Promise<string> {
    const preferred = (options.preferredInternalName || '').trim().toLowerCase();
    const fallbackNames = (options.fallbackDisplayNames || []).map((n) => n.trim().toLowerCase());
    const retries = options.retries ?? 6;
    const delayMs = options.delayMs ?? 1000;

    let lastFields: Array<{ InternalName?: string; Title?: string }> = [];

    for (let i = 0; i < retries; i++) {
      const fields: Array<{ InternalName?: string; Title?: string }> = await list.fields
        .select('InternalName', 'Title')
        .top(500)();
      lastFields = fields || [];

      const byInternal = preferred
        ? lastFields.find((f) => ((f.InternalName || '').trim().toLowerCase() === preferred))
        : undefined;
      if (byInternal?.InternalName) {
        return byInternal.InternalName;
      }

      const byTitle = lastFields.find((f) =>
        fallbackNames.indexOf((f.Title || '').trim().toLowerCase()) !== -1
      );
      if (byTitle?.InternalName) {
        return byTitle.InternalName;
      }

      if (i < retries - 1) {
        await this._delay(delayMs);
      }
    }

    const sample = lastFields
      .map((f) => `${f.Title || '(no title)'} [${f.InternalName || '(no internal name)'}]`)
      .slice(0, 30)
      .join(', ');

    const expectedName = options.preferredInternalName || (options.fallbackDisplayNames || []).join(' or ');
    throw new Error(
      `Column "${expectedName}" not found on list/library fields after retry. Available fields (first 30): ${sample}`
    );
  }

  private async _navigateToList(sp: SPFI, listTitle: string, targetSiteUrl: string): Promise<void> {
    const listInfo = await sp.web.lists
      .getByTitle(listTitle)
      .select('RootFolder/ServerRelativeUrl')
      .expand('RootFolder')();

    const serverRelativeUrl = listInfo?.RootFolder?.ServerRelativeUrl;
    if (!serverRelativeUrl) {
      throw new Error(`Created list "${listTitle}" but failed to resolve its URL.`);
    }

    // ServerRelativeUrl already contains "/sites/<site>/...". Build URL from origin to avoid duplicate site segments.
    const normalizedServerRelative = serverRelativeUrl.startsWith('/')
      ? serverRelativeUrl
      : `/${serverRelativeUrl}`;
    const origin = new URL(targetSiteUrl).origin;
    window.location.href = `${origin}${normalizedServerRelative}`;
  }

  private _escapeXml(value: string): string {
    return value
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  private _contactViewXml(definition: IContactViewDefinition): string {
    const groupByXml = definition.groupBy
      ? `<GroupBy Collapse="TRUE" GroupLimit="30"><FieldRef Name="${this._escapeXml(definition.groupBy)}" /></GroupBy>`
      : '';
    const orderByXml = `<OrderBy>${definition.orderBy
      .map((fieldName) => `<FieldRef Name="${this._escapeXml(fieldName)}" Ascending="TRUE" />`)
      .join('')}</OrderBy>`;
    const aggregationsXml = definition.countField
      ? `<Aggregations Value="On"><FieldRef Name="${this._escapeXml(definition.countField)}" Type="COUNT" /></Aggregations>`
      : '<Aggregations Value="Off" />';

    return `
<View
  Type="HTML"
  DisplayName="${this._escapeXml(definition.viewTitle)}"
  Name="${this._escapeXml(definition.viewTitle)}"
  Scope="RecursiveAll"
  TabularView="TRUE"
  ${definition.defaultView ? 'DefaultView="TRUE"' : ''}
>
  <Query>
    ${groupByXml}
    ${orderByXml}
  </Query>
  <ViewFields>
    ${definition.viewFields
      .map((fieldName) => `<FieldRef Name="${this._escapeXml(fieldName)}" />`)
      .join('')}
  </ViewFields>
  <RowLimit Paged="TRUE">30</RowLimit>
  ${aggregationsXml}
</View>`.trim();
  }

  private async _ensureContactView(options: {
    list: IList;
    viewTitle: string;
    viewUrlName?: string;
    viewXml: string;
    viewFieldInternalNames: string[];
    defaultView: boolean;
  }): Promise<void> {
    const { list, viewTitle, viewUrlName, viewXml, viewFieldInternalNames, defaultView } = options;

    let view: IView;
    try {
      await list.views.getByTitle(viewTitle)();
      view = list.views.getByTitle(viewTitle);
    } catch {
      // SharePoint derives the view URL from its first title. Create with the
      // requested URL name, then apply the administrator-facing display title.
      const initialTitle = viewUrlName || viewTitle;
      const created = await list.views.add(initialTitle, false, { DefaultView: defaultView });
      view = created.view;
    }

    await view.setViewXml(viewXml);

    if ((viewUrlName || viewTitle) !== viewTitle) {
      const initialTitle = viewUrlName || viewTitle;
      // SharePoint can ignore a case-only rename. A temporary distinct title
      // preserves the lowercase URL while producing the requested display name.
      if (initialTitle.toLowerCase() === viewTitle.toLowerCase()) {
        await view.update({ Title: `${viewTitle} contacts` });
      }
      await view.update({ Title: viewTitle });
    }

    // Ensure visible columns are correct.
    await view.fields.removeAll();
    const uniqueFields = Array.from(new Set(viewFieldInternalNames)).filter(Boolean);
    for (const f of uniqueFields) {
      try {
        await view.fields.add(f);
      } catch {
        // Ignore fields that cannot be added to this view.
      }
    }

    if (defaultView) {
      await view.update({ DefaultView: true });
    }
  }

  private async _configureContactViews(
    list: IList,
    requiredFields: Record<string, IListFieldInfo>
  ): Promise<void> {
    const fieldName = (configuredName: string): string => requiredFields[configuredName].InternalName;
    const group = fieldName(CONTACT_FIELDS.group);
    const supportArea = fieldName(CONTACT_FIELDS.supportArea);
    const person = fieldName(CONTACT_FIELDS.person);
    const title = 'Title';
    const jobTitle = fieldName(CONTACT_FIELDS.jobTitle);
    const email = fieldName(CONTACT_FIELDS.email);
    const workPhone = fieldName(CONTACT_FIELDS.workPhone);
    const mobile = fieldName(CONTACT_FIELDS.mobile);
    const teamsCall = fieldName(CONTACT_FIELDS.teamsCall);
    const teamsChat = fieldName(CONTACT_FIELDS.teamsChat);
    const definitions: IContactViewDefinition[] = [
      {
        viewTitle: 'All Items',
        defaultView: true,
        orderBy: [group, supportArea],
        viewFields: [title, group, supportArea, person],
        countField: person
      },
      {
        viewTitle: 'All items - expanded',
        viewUrlName: 'AllItemsExpanded',
        defaultView: false,
        orderBy: [group, supportArea],
        viewFields: [
          title,
          group,
          supportArea,
          person,
          jobTitle,
          email,
          workPhone,
          mobile,
          teamsCall,
          teamsChat,
          'Modified',
          'Editor'
        ],
        countField: person
      },
      {
        viewTitle: 'Grouped',
        viewUrlName: 'grouped',
        defaultView: false,
        groupBy: group,
        orderBy: [supportArea, person],
        viewFields: [supportArea, person, jobTitle, email, workPhone, mobile, teamsCall, teamsChat],
        countField: person
      }
    ];

    for (const definition of definitions) {
      await this._ensureContactView({
        list,
        viewTitle: definition.viewTitle,
        viewUrlName: definition.viewUrlName,
        defaultView: definition.defaultView,
        viewFieldInternalNames: definition.viewFields,
        viewXml: this._contactViewXml(definition)
      });
    }

    const allowedTitles = new Set(definitions.map((definition) => definition.viewTitle.toLowerCase()));
    const views: Array<{ Id?: string; Title?: string; Hidden?: boolean; PersonalView?: boolean }> = await list.views
      .select('Id', 'Title', 'Hidden', 'PersonalView')();
    for (const viewInfo of views || []) {
      const viewTitle = (viewInfo.Title || '').trim().toLowerCase();
      if (viewInfo.Id && !viewInfo.Hidden && !viewInfo.PersonalView && !allowedTitles.has(viewTitle)) {
        await list.views.getById(viewInfo.Id).delete();
      }
    }
  }

  private _listUrlName(title: string): string {
    // Keep the display title readable while preventing encoded spaces in the list or library URL.
    return title.replace(/\s+/g, '');
  }

  private _groupedViewXml(options: {
    viewTitle: string;
    groupFieldInternalName: string;
    viewFieldInternalNames: string[];
    sortFieldInternalName: string;
    defaultView: boolean;
  }): string {
    const {
      viewTitle,
      groupFieldInternalName,
      viewFieldInternalNames,
      sortFieldInternalName,
      defaultView
    } = options;

    const escapedViewTitle = this._escapeXml(viewTitle);
    const escapedGroupField = this._escapeXml(groupFieldInternalName);
    const escapedSortField = this._escapeXml(sortFieldInternalName);
    const viewFieldsXml = viewFieldInternalNames
      .map((fieldName) => `<FieldRef Name="${this._escapeXml(fieldName)}" />`)
      .join('');

    return `
<View
  Type="HTML"
  DisplayName="${escapedViewTitle}"
  Name="${escapedViewTitle}"
  Scope="RecursiveAll"
  TabularView="TRUE"
  ${defaultView ? 'DefaultView="TRUE"' : ''}
>
  <Query>
    <GroupBy Collapse="TRUE" GroupLimit="30">
      <FieldRef Name="${escapedGroupField}" />
    </GroupBy>
    <OrderBy>
      <FieldRef Name="${escapedSortField}" Ascending="TRUE" />
    </OrderBy>
  </Query>
  <ViewFields>
    ${viewFieldsXml}
  </ViewFields>
  <RowLimit Paged="TRUE">30</RowLimit>
</View>`.trim();
  }

  private async _ensureGroupedView(options: {
    list: IList;
    viewTitle: string;
    groupFieldInternalName: string;
    viewFieldInternalNames: string[];
    sortFieldInternalName: string;
    defaultView: boolean;
  }): Promise<void> {
    const {
      list,
      viewTitle,
      groupFieldInternalName,
      viewFieldInternalNames,
      sortFieldInternalName,
      defaultView
    } = options;

    let view: IView;
    try {
      // Throws if the view does not exist.
      await list.views.getByTitle(viewTitle)();
      view = list.views.getByTitle(viewTitle);
    } catch {
      const created = await list.views.add(viewTitle, false, {
        DefaultView: defaultView
      });
      view = created.view;
    }

    await view.setViewXml(
      this._groupedViewXml({
        viewTitle,
        groupFieldInternalName,
        viewFieldInternalNames,
        sortFieldInternalName,
        defaultView
      })
    );

    // Apply the requested columns in their exact display order.
    await view.fields.removeAll();
    for (const fieldName of viewFieldInternalNames) {
      await view.fields.add(fieldName);
    }

    await view.update({ DefaultView: defaultView });
  }

  private async _ensureSiteGroup(sp: SPFI, groupName: string): Promise<{ Id: number }> {
    try {
      return await sp.web.siteGroups.getByName(groupName)();
    } catch {
      try {
        const addResult = await sp.web.siteGroups.add({
          Title: groupName,
          Description: 'Contributors group for Pulse document libraries.'
        });
        return { Id: addResult.data.Id };
      } catch {
        throw new Error(
          `Unable to find or create SharePoint group "${groupName}".`
        );
      }
    }
  }

  private async _getDocumentContributorRoleId(sp: SPFI): Promise<number> {
    const roleDefinitions: Array<{ Id?: number; Name?: string }> = await sp.web.roleDefinitions
      .select('Id', 'Name')
      .top(200)();
    const requiredRoleName = DOCUMENT_CONTRIBUTOR_PERMISSION_LEVEL.toLowerCase();
    const roleDefinition = (roleDefinitions || []).find(
      (role) => (role.Name || '').trim().toLowerCase() === requiredRoleName
    );
    const roleDefinitionId = roleDefinition?.Id;

    if (!roleDefinitionId) {
      throw new Error(
        `Required permission level "${DOCUMENT_CONTRIBUTOR_PERMISSION_LEVEL}" ` +
        `was not found on the target site.`
      );
    }
    return roleDefinitionId;
  }

  private async _setDocumentLibraryPermissions(sp: SPFI, listTitle: string): Promise<void> {
    const list = sp.web.lists.getByTitle(listTitle);
    const targetSiteTitle = (this.state.targetSiteTitle || '').trim();
    if (!targetSiteTitle) {
      throw new Error('The target site title is unavailable. Test the target-site connection again.');
    }

    const groupName = `${targetSiteTitle} ${DOCUMENT_CONTRIBUTOR_GROUP_SUFFIX}`;
    // Resolve the permission level before creating a group so a missing tenant
    // prerequisite cannot leave behind an unused SharePoint group.
    const roleDefinitionId = await this._getDocumentContributorRoleId(sp);
    const group = await this._ensureSiteGroup(sp, groupName);

    // Resolve all prerequisites before changing inheritance. If assignment still fails,
    // restore inheritance so the new library is not left inaccessible.
    await list.breakRoleInheritance(false, true);
    try {
      await list.roleAssignments.add(group.Id, roleDefinitionId);
    } catch {
      try {
        await list.resetRoleInheritance();
      } catch {
        // The outer error tells the administrator to inspect permissions manually.
      }
      throw new Error(
        `Unable to grant "${DOCUMENT_CONTRIBUTOR_PERMISSION_LEVEL}" to group "${groupName}". ` +
        `Permission inheritance was restored where possible.`
      );
    }
  }

  private async _recycleIncompleteList(list: IList | undefined): Promise<string> {
    if (!list) {
      return '';
    }

    // Provisioning is treated as one operation. Recycling an empty, incomplete
    // artifact avoids leaving a deceptively usable list behind and remains recoverable.
    try {
      await list.recycle();
      return ' The incomplete list/library was moved to the SharePoint recycle bin.';
    } catch {
      return ' The incomplete list/library could not be recycled; inspect it manually.';
    }
  }

  private _normalizeAndValidateTargetSiteUrl(raw: string): string {
    const trimmed = (raw || '').trim();
    if (!trimmed) {
      throw new Error('Target site URL is required.');
    }

    let targetUrl: URL;
    let currentWebUrl: URL;
    try {
      targetUrl = new URL(trimmed);
      currentWebUrl = new URL(this.props.spfxContext.pageContext.web.absoluteUrl);
    } catch {
      throw new Error('Enter a complete SharePoint site URL, including https://.');
    }

    if (targetUrl.protocol !== 'https:') {
      throw new Error('The target site URL must use HTTPS.');
    }

    // SPFx authentication is scoped to the current tenant. Blocking another origin
    // prevents accidental requests to an unrelated SharePoint environment.
    if (targetUrl.origin.toLowerCase() !== currentWebUrl.origin.toLowerCase()) {
      throw new Error('The target site must be in the same SharePoint tenant as the Admin web part.');
    }

    const lowerPath = targetUrl.pathname.toLowerCase();
    if (
      lowerPath.includes('/_api') ||
      lowerPath.includes('/_layouts/') ||
      lowerPath.includes('/sitepages/') ||
      lowerPath.endsWith('.aspx')
    ) {
      throw new Error('Enter the site URL, not a SharePoint page or API URL.');
    }

    const normalizedPath = targetUrl.pathname.replace(/\/+$/, '');
    return `${targetUrl.origin}${normalizedPath || '/'}`;
  }

  private async _getProvisioningPermissions(sp: SPFI): Promise<IProvisioningPermissions> {
    let canCreateLists = false;
    let canManagePermissions = false;
    try {
      const [hasFullControl, hasManageWeb, hasManageLists, hasManagePermissions] = await Promise.all([
        sp.web.currentUserHasPermissions(PermissionKind.FullMask),
        sp.web.currentUserHasPermissions(PermissionKind.ManageWeb),
        sp.web.currentUserHasPermissions(PermissionKind.ManageLists),
        sp.web.currentUserHasPermissions(PermissionKind.ManagePermissions)
      ]);
      canCreateLists = hasFullControl || hasManageWeb || hasManageLists;
      canManagePermissions = hasFullControl || hasManagePermissions;
    } catch (error) {
      // Owners-group membership below remains a reliable fallback when the
      // permissions endpoint is unavailable or returns an unexpected response.
      // eslint-disable-next-line no-console
      console.error('AdminTools: currentUserHasPermissions failed', error);
    }

    let isOwnerMember = false;
    try {
      const loginName = (this.props.userLoginName || '').trim();
      if (loginName) {
        await sp.web.associatedOwnerGroup.users.getByLoginName(loginName)();
        isOwnerMember = true;
      }
    } catch (error) {
      // eslint-disable-next-line no-console
      console.error('AdminTools: associatedOwnerGroup.users lookup failed', error);
    }

    return {
      canCreateLists: canCreateLists || isOwnerMember,
      canManagePermissions: canManagePermissions || isOwnerMember
    };
  }

  private _onTargetSiteUrlChange(targetSiteUrl: string): void {
    // A changed URL must be re-tested; retaining prior permissions would allow
    // provisioning against a site the user did not validate.
    this.setState({
      targetSiteUrl,
      targetSiteTitle: '',
      isConnected: false,
      canCreateLists: false,
      canManagePermissions: false,
      connectionStatus: undefined,
      docStatus: undefined,
      contactStatus: undefined
    });
  }

  private async _testConnection(): Promise<void> {
    this.setState({
      isBusy: true,
      busyMessage: 'Testing connection...',
      connectionStatus: undefined
    });

    try {
      const targetSiteUrl = this._normalizeAndValidateTargetSiteUrl(this.state.targetSiteUrl);
      const sp = this._getSp(targetSiteUrl);
      const webInfo = await sp.web.select('Title', 'Url')();
      const permissions = await this._getProvisioningPermissions(sp);
      const canonicalSiteUrl = this._normalizeAndValidateTargetSiteUrl(webInfo?.Url || targetSiteUrl);

      let connectionStatus: IPanelStatus;
      if (!permissions.canCreateLists) {
        connectionStatus = {
          type: 'error',
          message: 'Connected, but you do not have permission to create lists on this site.'
        };
      } else {
        connectionStatus = {
          type: 'success',
          message: `Connected to ${webInfo?.Title || canonicalSiteUrl}.`
        };
      }

      this.setState({
        isConnected: true,
        canCreateLists: permissions.canCreateLists,
        canManagePermissions: permissions.canManagePermissions,
        targetSiteTitle: webInfo?.Title || '',
        targetSiteUrl: canonicalSiteUrl,
        connectionStatus
      });
    } catch (error: unknown) {
      this.setState({
        isConnected: false,
        canCreateLists: false,
        canManagePermissions: false,
        targetSiteTitle: '',
        connectionStatus: {
          type: 'error',
          message: this._errorMessage(error, 'Failed to connect to target site.')
        }
      });
    } finally {
      this.setState({ isBusy: false, busyMessage: undefined });
    }
  }

  private async _createDocumentLibrary(): Promise<void> {
    if (!this.state.isConnected) {
      this.setState({
        docStatus: { type: 'error', message: 'Test the connection first.' }
      });
      return;
    }

    if (!this.state.canCreateLists) {
      this.setState({
        docStatus: {
          type: 'error',
          message: 'Document-library creation requires Manage Lists.'
        }
      });
      return;
    }

    const title = (this.state.docLibraryTitle || '').trim();
    if (!title) {
      this.setState({
        docStatus: { type: 'error', message: 'Document library title is required.' }
      });
      return;
    }

    this.setState({ isBusy: true, busyMessage: 'Creating document library...', docStatus: undefined });
    let currentStep = 'initialize document library creation';
    let provisionedList: IList | undefined;
    let provisioningComplete = false;
    try {
      const sp = this._getSp(this.state.targetSiteUrl);
      currentStep = 'check whether list already exists';
      if (await this._listExists(sp, title)) {
        throw new Error(`A list/library with the title "${title}" already exists.`);
      }

      const listUrlName = this._listUrlName(title);
      if (!listUrlName) {
        throw new Error('The document library title must contain at least one non-space character.');
      }
      if (listUrlName !== title && await this._listExists(sp, listUrlName)) {
        throw new Error(`A list/library already uses the space-free name "${listUrlName}".`);
      }

      currentStep = 'resolve required content types';
      const [
        pulseDocumentContentTypeId,
        pulseLinkContentTypeId
      ] = await Promise.all([
        this._getContentTypeStringId(sp, DOCUMENT_CONTENT_TYPE_NAME),
        this._getContentTypeStringId(sp, DOCUMENT_LINK_CONTENT_TYPE_NAME)
      ]);

      currentStep = 'create document library and bind content types';
      // Create with the URL-safe name first, then restore the readable display title.
      const createdLibrary = await sp.web.lists.add(listUrlName, '', 101, true);
      const listId = createdLibrary.data.Id;
      if (!listId) {
        throw new Error('SharePoint created the document library but did not return its ID.');
      }

      const list = sp.web.lists.getById(listId);
      provisionedList = list;

      if (listUrlName !== title) {
        currentStep = 'apply the requested document-library display title';
        await list.update({ Title: title });
      }
      await list.contentTypes.addAvailableContentType(pulseDocumentContentTypeId);
      await list.contentTypes.addAvailableContentType(pulseLinkContentTypeId);
      await this._verifyListContentTypes(list, [
        { name: DOCUMENT_CONTENT_TYPE_NAME, siteContentTypeId: pulseDocumentContentTypeId },
        { name: DOCUMENT_LINK_CONTENT_TYPE_NAME, siteContentTypeId: pulseLinkContentTypeId }
      ]);

      // Delete the default "Document" content type if present.
      currentStep = 'remove default Document content type';
      const documentCts: Array<{ StringId?: string }> = await list.contentTypes
        .filter(`Name eq 'Document'`)
        .top(1)
        .select('StringId')();
      const defaultDocumentContentTypeId = documentCts?.[0]?.StringId;
      if (defaultDocumentContentTypeId) {
        await list.contentTypes.getById(defaultDocumentContentTypeId).delete();
      }

      // Views:
      // - Grouped by Topic (default)
      // - Grouped by Category
      // - Update All Documents view to show Topic and Category
      currentStep = 'resolve Topic/Category fields on library';
      const topicField = await this._resolveListFieldInternalName(list, {
        preferredInternalName: DOCUMENT_TOPIC_FIELD,
        fallbackDisplayNames: ['Topic']
      });
      const categoryField = await this._resolveListFieldInternalName(list, {
        preferredInternalName: DOCUMENT_CATEGORY_FIELD,
        fallbackDisplayNames: ['Category']
      });

      currentStep = 'create/update grouped views';
      await this._ensureGroupedView({
        list,
        viewTitle: 'Grouped by Topic',
        groupFieldInternalName: topicField,
        viewFieldInternalNames: [
          DOCUMENT_VIEW_FIELDS.nameWithEditMenu,
          topicField,
          categoryField
        ],
        sortFieldInternalName: DOCUMENT_VIEW_FIELDS.nameForSorting,
        defaultView: false
      });

      await this._ensureGroupedView({
        list,
        viewTitle: 'Grouped by Category',
        groupFieldInternalName: categoryField,
        viewFieldInternalNames: [
          DOCUMENT_VIEW_FIELDS.typeIcon,
          DOCUMENT_VIEW_FIELDS.nameWithEditMenu,
          topicField
        ],
        sortFieldInternalName: DOCUMENT_VIEW_FIELDS.nameForSorting,
        defaultView: false
      });

      currentStep = 'configure All Documents view';
      const allDocumentsView = list.views.getByTitle('All Documents');
      const allDocumentsFields = [
        DOCUMENT_VIEW_FIELDS.typeIcon,
        DOCUMENT_VIEW_FIELDS.nameWithEditMenu,
        categoryField,
        topicField,
        DOCUMENT_VIEW_FIELDS.modified,
        DOCUMENT_VIEW_FIELDS.modifiedBy,
        DOCUMENT_VIEW_FIELDS.contentType
      ];

      // Replace the existing fields so Jen's requested order is deterministic.
      await allDocumentsView.fields.removeAll();
      for (const fieldName of allDocumentsFields) {
        await allDocumentsView.fields.add(fieldName);
      }
      await allDocumentsView.update({ DefaultView: true });

      // TODO: Re-enable unique library permissions after Learning Services confirms
      // that the production group and permission level are ready.
      // currentStep = 'break inheritance and grant contributor group permissions';
      // await this._setDocumentLibraryPermissions(sp, title);
      provisioningComplete = true;

      this.setState({
        docStatus: { type: 'success', message: `Document library "${title}" created successfully.` }
      });
      try {
        await this._navigateToList(sp, title, this.state.targetSiteUrl);
      } catch {
        this.setState({
          docStatus: {
            type: 'info',
            message: `Document library "${title}" was created, but automatic navigation failed.`
          }
        });
      }
    } catch (error: unknown) {
      const rollbackMessage = provisioningComplete
        ? ''
        : await this._recycleIncompleteList(provisionedList);
      this.setState({
        docStatus: {
          type: 'error',
          message: `Step failed: ${currentStep}. ` +
            `${this._errorMessage(error, 'Failed to create the document library.')}${rollbackMessage}`
        }
      });
    } finally {
      this.setState({ isBusy: false, busyMessage: undefined });
    }
  }

  private async _createContactList(): Promise<void> {
    if (!this.state.isConnected) {
      this.setState({
        contactStatus: { type: 'error', message: 'Test the connection first.' }
      });
      return;
    }

    if (!this.state.canCreateLists) {
      this.setState({
        contactStatus: { type: 'error', message: 'Contact-list creation requires Manage Lists.' }
      });
      return;
    }

    const title = (this.state.contactListTitle || '').trim();
    if (!title) {
      this.setState({
        contactStatus: { type: 'error', message: 'Contact list title is required.' }
      });
      return;
    }

    this.setState({ isBusy: true, busyMessage: 'Creating contact list...', contactStatus: undefined });
    let currentStep = 'initialize contact-list creation';
    let provisionedList: IList | undefined;
    let provisioningComplete = false;
    try {
      const sp = this._getSp(this.state.targetSiteUrl);
      currentStep = 'check whether list already exists';
      if (await this._listExists(sp, title)) {
        throw new Error(`A list/library with the title "${title}" already exists.`);
      }
      const listUrlName = this._listUrlName(title);
      if (!listUrlName) {
        throw new Error('The contact list title must contain at least one non-space character.');
      }
      if (listUrlName !== title && await this._listExists(sp, listUrlName)) {
        throw new Error(`A list/library already uses the space-free name "${listUrlName}".`);
      }

      // Resolve the shared contact content type, pulling it from the hub when necessary.
      currentStep = 'resolve the required contact content type';
      const contactContentTypeId = await this._getContentTypeStringId(sp, CONTACT_CONTENT_TYPE_NAME);

      // Create the custom list and bind the existing site content type directly.
      currentStep = 'create the contact list and bind its content type';
      // Create with the URL-safe name first, then restore the readable display
      // title. SharePoint keeps the original RootFolder URL after the rename.
      const createdList = await sp.web.lists.add(listUrlName, '', 100, true, {
        EnableAttachments: false,
        EnableModeration: false,
        EnableVersioning: true,
        EnableMinorVersions: false,
        EnableFolderCreation: false,
        NoCrawl: false,
        ForceCheckout: false
      });
      const listId = createdList.data.Id;
      if (!listId) {
        throw new Error('SharePoint created the contact list but did not return its ID.');
      }
      const list = sp.web.lists.getById(listId);
      provisionedList = list;
      if (listUrlName !== title) {
        currentStep = 'apply the requested contact-list display title';
        await list.update({ Title: title });
      }
      await list.contentTypes.addAvailableContentType(contactContentTypeId);
      await this._verifyListContentTypes(list, [
        { name: CONTACT_CONTENT_TYPE_NAME, siteContentTypeId: contactContentTypeId }
      ]);

      currentStep = 'validate the contact content-type contract';
      await this._validateContactContentTypeContract(list, contactContentTypeId);

      // Remove the default Item content type only after the required replacement is verified.
      currentStep = 'remove the default Item content type';
      const itemContentTypes: Array<{ StringId?: string }> = await list.contentTypes
        .filter(`Name eq 'Item'`)
        .top(1)
        .select('StringId')();
      const itemContentTypeId = itemContentTypes?.[0]?.StringId;
      if (itemContentTypeId) {
        await list.contentTypes.getById(itemContentTypeId).delete();
      }

      // Apply remaining settings (and max versions) using list MERGE.
      currentStep = 'apply contact-list settings';
      await list.update({
        ContentTypesEnabled: true,
        MajorVersionLimit: 50,
        DisableCommenting: true,
        EnableAttachments: false,
        EnableModeration: false,
        NoCrawl: false,
        EnableFolderCreation: false,
        EnableVersioning: true,
        EnableMinorVersions: false
      } as Partial<IListInfo>);

      currentStep = 'validate the contact-list columns';
      const requiredFields = await this._resolveRequiredListFields(
        list,
        CONTACT_FIELD_INTERNAL_NAMES
      );
      currentStep = 'create the contact-list views';
      await this._configureContactViews(list, requiredFields);
      provisioningComplete = true;

      this.setState({
        contactStatus: { type: 'success', message: `Contact list "${title}" created successfully.` }
      });
      try {
        await this._navigateToList(sp, title, this.state.targetSiteUrl);
      } catch {
        this.setState({
          contactStatus: {
            type: 'info',
            message: `Contact list "${title}" was created, but automatic navigation failed.`
          }
        });
      }
    } catch (error: unknown) {
      const rollbackMessage = provisioningComplete
        ? ''
        : await this._recycleIncompleteList(provisionedList);
      this.setState({
        contactStatus: {
          type: 'error',
          message: `Step failed: ${currentStep}. ` +
            `${this._errorMessage(error, 'Failed to create the contact list.')}${rollbackMessage}`
        }
      });
    } finally {
      this.setState({ isBusy: false, busyMessage: undefined });
    }
  }

  public render(): React.ReactElement<IAdminToolsProps> {
    return (
      <section className={styles.adminTools}>
        <div className={`${styles.panel} ${styles.panelWithOverlay}`}>
          {this.state.isBusy && (
            <div className={styles.busyOverlay} role="status" aria-live="polite">
              <div className={styles.spinner} />
              <div className={styles.busyText}>{this.state.busyMessage || 'Working...'}</div>
            </div>
          )}
          <div className={styles.section}>
            <div className={styles.sectionTitle}>Target site connection</div>
            <div className={styles.fieldRow}>
              <input
                className={styles.textInput}
                type="text"
                value={this.state.targetSiteUrl}
                disabled={this.state.isBusy}
                onChange={(e) => this._onTargetSiteUrlChange(e.target.value)}
                placeholder="Enter target site URL (https://.../sites/...)"
              />
              <button
                className={styles.primaryButton}
                type="button"
                disabled={this.state.isBusy}
                onClick={() => this._testConnection()}
              >
                Test connection
              </button>
            </div>
            {this.state.connectionStatus && (
              <div
                className={`${styles.status} ${
                  this.state.connectionStatus.type === 'error'
                    ? styles.statusError
                    : this.state.connectionStatus.type === 'success'
                      ? styles.statusSuccess
                      : styles.statusInfo
                }`}
              >
                {this.state.connectionStatus.message}
              </div>
            )}
          </div>

          {!this.state.isConnected && (
            <div className={`${styles.status} ${styles.statusInfo}`}>
              Connect to a target site first.
            </div>
          )}

          {this.state.isConnected && !this.state.canCreateLists && (
            <div className={`${styles.status} ${styles.statusError}`}>
              You do not have permission to create lists on the connected target site.
            </div>
          )}

          {this.state.isConnected && this.state.canCreateLists && (
            <>
              <div className={styles.section}>
                <div className={styles.sectionTitle}>Document library</div>
                <div className={styles.fieldRow}>
                  <input
                    className={styles.textInput}
                    type="text"
                    value={this.state.docLibraryTitle}
                    disabled={this.state.isBusy}
                    onChange={(e) => this.setState({ docLibraryTitle: e.target.value })}
                    placeholder="Enter document library title"
                  />
                  <button
                    className={styles.primaryButton}
                    type="button"
                    disabled={this.state.isBusy}
                    onClick={() => this._createDocumentLibrary()}
                  >
                    Create new document library
                  </button>
                </div>
                {this.state.docStatus && (
                  <div
                    className={`${styles.status} ${
                      this.state.docStatus.type === 'error'
                        ? styles.statusError
                        : this.state.docStatus.type === 'success'
                          ? styles.statusSuccess
                          : styles.statusInfo
                    }`}
                  >
                    {this.state.docStatus.message}
                  </div>
                )}
              </div>

              <div className={styles.section}>
                <div className={styles.sectionTitle}>Contact list</div>
                <div className={styles.fieldRow}>
                  <input
                    className={styles.textInput}
                    type="text"
                    value={this.state.contactListTitle}
                    disabled={this.state.isBusy}
                    onChange={(e) => this.setState({ contactListTitle: e.target.value })}
                    placeholder="Enter contact list title"
                  />
                  <button
                    className={styles.primaryButton}
                    type="button"
                    disabled={this.state.isBusy}
                    onClick={() => this._createContactList()}
                  >
                    Create new contact list
                  </button>
                </div>
                {this.state.contactStatus && (
                  <div
                    className={`${styles.status} ${
                      this.state.contactStatus.type === 'error'
                        ? styles.statusError
                        : this.state.contactStatus.type === 'success'
                          ? styles.statusSuccess
                          : styles.statusInfo
                    }`}
                  >
                    {this.state.contactStatus.message}
                  </div>
                )}
              </div>
            </>
          )}
        </div>
      </section>
    );
  }
}
