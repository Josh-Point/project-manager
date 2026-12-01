# PoINT Project Manager — GitHub Pages + Microsoft Graph

This is the deployable standalone Prototype 16 interface. The screen layout and workflow are retained; the browser `localStorage` data layer has been replaced with:

`Microsoft sign-in (MSAL) → delegated Microsoft Graph → existing SharePoint PM lists`

## Included files

- `index.html` — Prototype 16 interface and workflow.
- `config.js` — Entra and SharePoint settings.
- `graph-data-service.js` — direct Microsoft Graph read/write adapter.
- `SHAREPOINT_DATA_MODEL-16.md` — agreed data model reference.
- `.nojekyll` — prevents GitHub Pages/Jekyll processing.

No build step, Node.js server, Azure subscription, Azure Function, or client secret is required.

## Fixed production configuration

- Site: `https://pointretail.sharepoint.com/sites/projects`
- GitHub Pages URL / SPA redirect: `https://josh-point.github.io/project-manager/`
- Client ID: `4ebc822e-9e02-4461-bae7-0813f8df351a`
- Tenant ID: `bf0ec7b5-80c4-415b-a331-b199d58e5e2d`
- Delegated Microsoft Graph permissions: `User.Read`, `Sites.ReadWrite.All`

The identifiers are public SPA configuration, not secrets. Do not create or place a client secret in these files.

## Deploy with the GitHub website

1. Open `https://github.com/Josh-Point/project-manager`.
2. Upload the five files from this package to the repository root.
3. Ensure the main page is named exactly `index.html`.
4. Commit the files to the branch used by GitHub Pages (normally `main`).
5. Open **Settings → Pages**.
6. Under **Build and deployment**, choose **Deploy from a branch**.
7. Choose `main` and `/ (root)`, then save.
8. Wait for the Pages deployment to finish, then open `https://josh-point.github.io/project-manager/` in a private/incognito window.

## Deploy with Git

```bash
git clone https://github.com/Josh-Point/project-manager.git
cd project-manager
# Copy index.html, config.js, graph-data-service.js,
# SHAREPOINT_DATA_MODEL-16.md and .nojekyll into this directory.
git add index.html config.js graph-data-service.js SHAREPOINT_DATA_MODEL-16.md .nojekyll
git commit -m "Connect Prototype 16 to SharePoint with Microsoft Graph"
git push origin main
```

## Verify the Entra app before testing

In Microsoft Entra admin center, open **PoINT Project Manager** and verify:

1. **Authentication → Single-page application** contains exactly:
   `https://josh-point.github.io/project-manager/`
2. **API permissions → Microsoft Graph → Delegated permissions** contains:
   - `User.Read`
   - `Sites.ReadWrite.All`
3. There is no client secret.

The first user may be asked to consent. If organisational consent policy blocks it, an administrator must grant consent to the configured delegated permissions.

## Acceptance test 1 — Microsoft sign-in and Standard Project read

1. Open `https://josh-point.github.io/project-manager/`.
2. Select **Sign in with Microsoft**.
3. Use a Point Retail tenant account with access to the Projects SharePoint site.
4. Confirm the footer changes to **SharePoint connected · live data**.
5. Open **Templates**.
6. Confirm **Standard Project** appears. This record must come from `PM Templates`; refreshing or using another authorised browser must show the same record.
7. In SharePoint, confirm the application did not create duplicate `Standard Project` rows.

## Acceptance test 2 — template write

Use a temporary record so the live template is not changed during the first write test.

1. In **Templates**, choose **New template**.
2. Name it `GRAPH TEST - DELETE`.
3. Add two milestones, for example:
   - `Project Start | Internal | 0`
   - `Client Approval | Client Facing | 7`
4. Save it.
5. In SharePoint, verify:
   - one new row exists in `PM Templates`;
   - two linked rows exist in `PM Template Milestones`;
   - the second row depends on the first;
   - calendar-day offsets, categories and sort order are populated.
6. Delete the temporary template in the HTML and confirm its header and milestone rows are removed from SharePoint.

## Acceptance test 3 — project and review write

Run this only after **Standard Project** has at least one configured template milestone.

1. Choose **Create Job** and create `TEST-001`.
2. Select Account Manager and Project Manager.
3. Select **Standard Project**, review the generated baseline and approve it.
4. In SharePoint, verify one `PM Projects` row and the linked `PM Milestones` rows.
5. In the HTML, change one unlocked milestone date and choose **Accept changes** with a review note.
6. Verify:
   - one `PM Reviews` row;
   - one `PM Milestone History` row for each changed milestone;
   - updated `CurrentAcceptedDate` values;
   - chronological `SortOrder` values (10, 20, 30…);
   - `TargetCompletion` and programme health updated on the project.
7. Delete the test records directly in SharePoint only after confirming the test is complete and no lookup dependencies remain.

## Manager dropdown configuration

With only `User.Read` and `Sites.ReadWrite.All`, Microsoft Graph does not expose SharePoint-group membership as a direct roster endpoint. To stay within the permissions already configured, `config.js` contains the approved display names for **Project Management @ PoINT Retail**:

```js
projectManagementGroupMemberNames: [
  'Josh Stevens',
  'Siri Nallamothu'
]
```

The app resolves those names to numeric SharePoint user IDs from the site's user information. When the group changes, update this array and redeploy. Each listed person must already be known to the SharePoint site (normally achieved by being a site/group member and visiting the site). Existing project assignments are retained even if a name is later removed from the configuration.

## Existing-schema compatibility

The adapter inspects each SharePoint list's columns before writing. It supports the provisioned Prototype 16 schema and automatically uses the six optional integration-upgrade columns when present:

- `PM Projects`: `TemplateVersion`, `InternalNotes`
- `PM Milestones`: `DependencyType`
- `PM Template Milestones`: `DependencyType`, `TemplateOffsetDays`
- `PM Milestone History`: `BaselineVarianceDays`

If those columns are absent, unsupported fields are omitted and dependency type/template offsets are derived from the existing lookup and offset fields. No list reprovisioning is required for the first read test.

## Operational and security notes

- The HTML and IDs are public on GitHub Pages; SharePoint data is not embedded in the files.
- Every Graph request uses the signed-in user's delegated token. The user can do only what both the app permission and their SharePoint permissions allow.
- `Sites.ReadWrite.All` is broad across sites available to the user. The code targets only `/sites/projects`, but this is not equivalent to server-side `Sites.Selected` enforcement.
- Browser-only multi-list writes cannot provide a true server transaction. The adapter performs ordered writes, optimistic ETag checks and best-effort compensation if a later write fails. Do not close the tab during a write.
- The external/public client tracker remains disabled. A static browser application must not store client passwords or expose client-safe data without a separate publishing design.
- The Microsoft authentication library is loaded from Microsoft's CDN. If that CDN is blocked, the sign-in screen reports that the library did not load.

## Troubleshooting

### Redirect URI mismatch

Confirm the Entra SPA redirect URI is exactly `https://josh-point.github.io/project-manager/`, including the trailing slash.

### Permission or consent error

Confirm `User.Read` and `Sites.ReadWrite.All` are delegated Microsoft Graph permissions and the signed-in user can open `https://pointretail.sharepoint.com/sites/projects`.

### Required list not found

Verify these list titles are unchanged:

- PM Projects
- PM Milestones
- PM Reviews
- PM Milestone History
- PM Templates
- PM Template Milestones

### Manager is missing

Confirm the person's display name in `config.js` exactly matches Microsoft 365/SharePoint and that the person is known to the site.

### Blank template milestone list

The existing `Standard Project` header can load while having zero linked `PM Template Milestones`. Open the template in the HTML, add milestones and save; do not rely on an unlinked `Test Milestone` row.
