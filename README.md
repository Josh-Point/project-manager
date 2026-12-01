# PoINT Project Manager — locally bundled replacement package

Build: `16.2.0-local-auth`  
Production URL: `https://josh-point.github.io/project-manager/`

This folder is a complete repository-root replacement for the standalone Prototype 16 application. It removes the runtime authentication-library CDN request that caused **Microsoft sign-in library did not load**.

No manual JavaScript editing is required. Replace the repository-root copies of the supplied files with every file in this folder.

## Included files

- `index.html` — Prototype 16 interface and workflow; loads the authentication component locally.
- `msal-browser.min.js` — locally hosted, app-specific MSAL-compatible authentication client using authorization-code flow with PKCE.
- `graph-data-service.js` — Microsoft Graph and SharePoint data service with guarded initialization.
- `config.js` — production application, tenant, redirect, permission and site settings.
- `AUTH-NOTICE.md` — security and provenance notes for the local authentication component.
- `.nojekyll` — keeps GitHub Pages in static-file mode.
- `SHA256SUMS.txt` — checksums for package verification.

No client secret is used or required. Read `AUTH-NOTICE.md` before deployment; the bundled compatibility client is app-specific and is not the Microsoft-published `@azure/msal-browser` distribution.

## Fixed production configuration

- Client ID: `4ebc822e-9e02-4461-bae7-0813f8df351a`
- Tenant ID: `bf0ec7b5-80c4-415b-a331-b199d58e5e2d`
- SPA redirect URI: `https://josh-point.github.io/project-manager/`
- Microsoft Graph delegated permissions: `User.Read`, `Sites.ReadWrite.All`
- SharePoint site: `https://pointretail.sharepoint.com/sites/projects`

## What changed

1. `index.html` loads `msal-browser.min.js` from the same GitHub Pages deployment instead of `alcdn.msauth.net`.
2. Authentication startup still creates one client instance and awaits initialization and redirect processing once.
3. Concurrent startup calls reuse the same promise.
4. `signIn()`, `signOut()` and token acquisition defensively initialize the client.
5. Popup sign-in falls back to redirect only when the popup is genuinely blocked.
6. Sign-in controls stay disabled while authentication is running.
7. Cache-busting URLs use build `16.2.0-local-auth` so old HTML and JavaScript cannot be mixed.
8. Prototype 16 CSS, layout, SharePoint schema and workflow are unchanged.

## Replace the GitHub repository files

1. Download and extract the ZIP package.
2. Open the extracted `deploy` folder.
3. Open `https://github.com/Josh-Point/project-manager` and select the `main` branch.
4. Confirm you are at the repository root—the file list containing the current `index.html`, `config.js` and `graph-data-service.js`.
5. Select **Add file → Upload files**.
6. Drag **all files inside `deploy`** onto the upload page. Do not upload the `deploy` folder itself.
7. Confirm that GitHub shows these files, including the new `msal-browser.min.js` and `AUTH-NOTICE.md`.
8. Commit directly to `main` with:

   `Replace Project Manager with locally bundled sign-in build`

9. Wait for the GitHub Pages deployment to show a green check.

The repository root should contain at least:

```text
.nojekyll
AUTH-NOTICE.md
config.js
graph-data-service.js
index.html
msal-browser.min.js
README.md
SHA256SUMS.txt
```

## Clean sign-in test

1. Close every existing Project Manager tab.
2. Open an InPrivate/Incognito window.
3. Open `https://josh-point.github.io/project-manager/`.
4. Confirm the **Microsoft sign-in library did not load** message no longer appears.
5. Select **Sign in with Microsoft** once.
6. Choose a Point Retail Microsoft 365 account that can open the Projects SharePoint site.
7. If Microsoft shows a consent screen, verify that it lists only the configured delegated permissions (`User.Read` and `Sites.ReadWrite.All`) before accepting, subject to your organisation's consent policy.
8. Confirm the top button changes to **Sign out** and the connection label reads **SharePoint connected · live data**.

## Test SharePoint data

1. Select **Templates**.
2. Confirm **Standard Project** appears.
3. Refresh once and confirm it remains visible.
4. Optionally compare it with the same item in the SharePoint **PM Templates** list. Loading the application must not create a duplicate.

Passing this test proves the chain:

```text
GitHub Pages local authentication component → Microsoft sign-in →
delegated Microsoft Graph → pointretail.sharepoint.com/sites/projects → PM Templates
```

## Troubleshooting

### The local sign-in component did not load

Confirm `msal-browser.min.js` is in the repository root beside `index.html`, then confirm the latest Pages deployment completed. Re-upload every file from `deploy`; do not upload only `index.html`.

### Redirect URI mismatch

In Microsoft Entra, confirm this exact **Single-page application** redirect URI, including the final slash:

`https://josh-point.github.io/project-manager/`

### Popup is blocked

The application automatically uses a full-page redirect if the browser blocks the sign-in popup. Allow popups for the site if you prefer popup sign-in.

### Consent or permission denied

Confirm the app has delegated Microsoft Graph permissions `User.Read` and `Sites.ReadWrite.All`, and confirm the signed-in user can open `https://pointretail.sharepoint.com/sites/projects` directly.

### Required SharePoint list not found

Confirm these list titles are unchanged:

- PM Projects
- PM Milestones
- PM Reviews
- PM Milestone History
- PM Templates
- PM Template Milestones

### Standard Project is absent

Open the SharePoint **PM Templates** list and verify that the item is named exactly `Standard Project`. An inactive template still appears in Templates administration but is not offered when creating a job.

### Browser still shows an old error

Confirm the latest deployment finished, close all Project Manager tabs and reopen the production URL in an InPrivate/Incognito window. This build requests:

- `msal-browser.min.js?v=16.2.0-local-auth`
- `config.js?v=16.2.0-local-auth`
- `graph-data-service.js?v=16.2.0-local-auth`

## Operational notes

- Client and tenant IDs and the redirect URI are public SPA configuration, not secrets.
- Do not add a client secret to browser code.
- SharePoint data is not embedded in the GitHub Pages files.
- Authentication and Graph traffic still go directly to Microsoft; only the JavaScript dependency is local.
- Every Graph request runs with the signed-in user's delegated access and remains limited by that user's SharePoint permissions.
- `Sites.ReadWrite.All` is broader than the one Projects site even though this code targets only that site.
- The external/public client tracker remains disabled in this browser-only build.
