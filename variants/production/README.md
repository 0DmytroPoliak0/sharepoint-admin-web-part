# Pulse Admin Web Part

Standalone SPFx solution for the Pulse Admin Tools web part.

## Contains

- Admin Tools web part
- Contact-list provisioning
- Document-library provisioning

This solution intentionally uses its own SharePoint solution identity and does
not contain Contact Page Info, Footer, DST Catalogue, Panel Opener, or other
Pulse components.

Provisioning uses direct, narrowly imported PnPjs modules. The project does not
depend on `sp-js-provisioning`, Fluent UI, Teams components, or SPFx extension
packages.

## Package identity

- Solution: `FraserHealth Pulse Admin`
- Solution ID: `fd7f46ad-da80-4523-9cb6-b7ad3a009f3a`
- Admin component ID: `fe4e5777-9e42-4075-b572-9982151b2329`
- Output: `sharepoint/solution/sl-pulse-admin.sppkg`

## Contact-list schema

Contact lists bind the existing `FH Pulse Contact List` content type and require
these internal field names:

- `FHPulseContactListSupportArea`
- `FHPulseContactListGroup`
- `FHPulseContactListPerson`
- `FHPulseContactListJobTitle`
- `FHPulseContactListEmail`
- `FHPulseContactListWorkPhone`
- `FHPulseContactListMobile`
- `FHPulseContactListTeamsCall`
- `FHPulseContactListTeamsChat`

Contact-list display titles retain the administrator's spacing, while their
SharePoint URL names have whitespace removed. Search crawling is enabled and
Title remains available to views. Its Hidden/Optional behavior is inherited
from—and validated against—the shared site content type rather than overridden
on each list.

Exactly three visible views are provisioned:

- `All Items` (`AllItems.aspx`) is the default compact view.
- `All items - expanded` (`AllItemsExpanded.aspx`) includes all contact details,
  Teams actions, and modification metadata.
- `Grouped` (`grouped.aspx`) groups dynamically by Group.

The views use the content type's exact internal field names, count Person in the
totals row, and contain no hard-coded contact-group value.

## Document-library contract

Document libraries bind `FH Pulse document` and `FH Pulse link to document`, remove
the default `Document` content type, and create views grouped by
`FHPulseTopic` and `FHPulseDocumentCategory`.

`All Documents` is the default view and displays Type, Name, FH Document
category, Topic, Modified, Modified By, and Content Type in that order.
`Grouped by Category` displays Type, Name, and Topic. Both grouped views sort
by Name in ascending order.

Document-library display titles retain the administrator's spacing, while their SharePoint URL names have whitespace removed.

Unique document-library permissions are temporarily deferred. New libraries
retain the target site's inherited permissions until Learning Services confirms
the contributor group and permission level required for production.

## Production safeguards

- Target URLs must be HTTPS site URLs in the same SharePoint tenant.
- Editing the target URL invalidates the prior connection and permission check.
- Contact-list and document-library creation require Manage Lists.
- Content types and required internal fields are verified after provisioning.
- Incomplete lists or libraries are moved to the SharePoint recycle bin when a
  later provisioning step fails.
- Automatic-navigation failures do not misreport an otherwise successful build.
