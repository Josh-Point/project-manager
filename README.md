# PoINT Project Manager — complete replacement package

Build: `16.1.0-msal-fix`  
Production URL: `https://josh-point.github.io/project-manager/`

This folder is a complete replacement for the deployed standalone Prototype 16 application. Do not copy code snippets or manually merge JavaScript. Replace the repository-root copies of the supplied files with these files.

## Included files

- `index.html` — the Prototype 16 interface and workflow, with guarded authentication startup.
- `graph-data-service.js` — MSAL, Microsoft Graph and SharePoint data service.
- `config.js` — fixed production application, tenant, redirect, permission and site settings.
- `.nojekyll` — keeps GitHub Pages in static-file mode.
- `README.md` — deployment and test steps.
- `SHA256SUMS.txt` — checksums for package verification.

No client secret is used or required.

## Fixed production configuration

- Client ID: `4ebc822e-9e02-4461-bae7-0813f8df351a`
- Tenant ID: `bf0ec7b5-80c4-415b-a331-b199d58e5e2d`
- SPA redirect URI: `https://josh-point.github.io/project-manager/`
- Microsoft Graph delegated permissions: `User.Read`, `Sites.ReadWrite.All`
- SharePoint site: `https://pointretail.sharepoint.com/sites/projects`

## What this replacement fixes

The earlier build could expose the sign-in button after an incomplete authentication startup. Its popup fallback could then hide the original error behind:

`Cannot read properties of null (reading 'loginRedirect')`

This replacement:

1. Creates one MSAL `PublicClientApplication` instance.
2. Awaits MSAL initialization and redirect processing exactly once.
3. Makes concurrent or repeated initialization calls reuse the same promise.
4. Makes `signIn()`, `signOut()` and token acquisition initialize MSAL defensively.
5. Uses redirect fallback only when a popup is genuinely blocked, not for every popup-related message.
6. Disables the sign-in controls while authentication is running.
7. Adds versioned script URLs so GitHub Pages/browser caches do not mix old and new files.
8. Preserves the Prototype 16 CSS and application workflow.

## Replace the repository files using the GitHub website

1. Download and extract the ZIP package.
2. Open `replacement-package/deploy` on your computer.
3. Open `https://github.com/Josh-Point/project-manager` and select the `main` branch.
4. Confirm you are at the repository root—the file list containing the existing `index.html`, `config.js` and `graph-data-service.js`.
5. Select **Add file → Upload files**.
6. Drag **all files inside the extracted `deploy` folder** onto the upload page. Do not upload the `deploy` folder itself.
7. GitHub will show the matching files as changed/replaced. Use the commit message:

   `Replace Project Manager with corrected MSAL build`

8. Commit directly to `main`.
9. Open the repository's **Actions** or **Deployments** area and wait for the GitHub Pages deployment to show a green check.

The repository root should contain at least:

```text
.nojekyll
config.js
graph-data-service.js
index.html
README.md
SHA256SUMS.txt
```

Extra reference documents may remain in the repository; the application does not load them.

## Clean test of Microsoft sign-in

1. Close every existing Project Manager tab.
2. Open an InPrivate/Incognito window. This avoids an old service or HTML file remaining in the browser cache.
3. Open `https://josh-point.github.io/project-manager/`.
4. The page should show **Sign in to Project Manager** without the old `loginRedirect` null error.
5. Select **Sign in with Microsoft** once. The control changes to **Signing in…** while the request is active.
6. Choose a Point Retail Microsoft 365 account that can open the Projects SharePoint site.
7. If Microsoft shows a consent screen, verify that it lists only the configured delegated permissions (`User.Read` and `Sites.ReadWrite.All`) before accepting, subject to your organisation's consent policy.
8. After sign-in, the top button should say **Sign out** and the connection label should say **SharePoint connected · live data**.

## Test that Standard Project loads from PM Templates

1. After successful sign-in, select **Templates** in the left navigation.
2. Confirm that **Standard Project** appears.
3. Refresh the browser. Confirm that **Standard Project** still appears.
4. Optionally open SharePoint in a second tab and confirm the same record exists in **PM Templates**. The application must not create a duplicate just by loading it.

Passing this test proves the chain:

```text
GitHub Pages → MSAL sign-in → delegated Microsoft Graph →
https://pointretail.sharepoint.com/sites/projects → PM Templates
```

## If the test does not pass

### Microsoft sign-in library did not load

Disable a content blocker for the page or try another network/browser. The app loads MSAL from Microsoft's `alcdn.msauth.net` CDN.

### Redirect URI mismatch

In Microsoft Entra, confirm the application has this exact **Single-page application** redirect URI, including the final slash:

`https://josh-point.github.io/project-manager/`

### Consent or permission denied

Confirm the app has the delegated Microsoft Graph permissions `User.Read` and `Sites.ReadWrite.All`, and confirm the signed-in user can open `https://pointretail.sharepoint.com/sites/projects` directly.

### Required SharePoint list not found

Confirm these list titles are unchanged:

- PM Projects
- PM Milestones
- PM Reviews
- PM Milestone History
- PM Templates
- PM Template Milestones

### Sign-in works but Standard Project is absent

Open the SharePoint **PM Templates** list and verify that the item is named exactly `Standard Project`. If the item exists but is inactive, it will still be loaded into the Templates administration screen; it simply will not be offered for new projects.

### A browser still shows the old null error

Confirm the latest GitHub Pages deployment finished, close all Project Manager tabs, and reopen the production URL in an InPrivate/Incognito window. The replacement `index.html` requests:

- `config.js?v=16.1.0-msal-fix`
- `graph-data-service.js?v=16.1.0-msal-fix`

Those versioned URLs prevent the repaired HTML from loading the previous JavaScript file.

## Operational notes

- The IDs and redirect URI in `config.js` are public SPA configuration, not secrets.
- Do not add a client secret to browser code.
- SharePoint data is not embedded in the GitHub Pages files.
- Every Graph request runs with the signed-in user's delegated access and is limited by that user's SharePoint permissions.
- `Sites.ReadWrite.All` is broader than the one Projects site even though this code targets only that site.
- The external/public client tracker remains disabled in this browser-only build.
