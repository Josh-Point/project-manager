# Authentication component notice

This deployment includes `msal-browser.min.js` locally so the application does not load authentication JavaScript from a third-party CDN.

The included file is a **PoINT Project Manager compatibility client**, not the Microsoft-published `@azure/msal-browser` distribution. It implements only the API surface this application uses and performs Microsoft identity platform OAuth 2.0 authorization-code flow with PKCE directly in the browser.

Security properties:

- no client secret is present;
- authorization responses are protected by random `state` and `nonce` values;
- authorization codes use an S256 PKCE challenge;
- the signed-in account, access token and refresh token are stored in this site's browser `localStorage` so another tab or a browser restart can reuse sign-in for up to 24 hours; they are cleared at the 24-hour boundary or on explicit sign-out;
- popup transactions use same-origin `postMessage` checks;
- expired access tokens are refreshed using the Microsoft token endpoint when a refresh token is available;
- all identity and Microsoft Graph network calls still go directly to Microsoft (`login.microsoftonline.com` and `graph.microsoft.com`).

The adapter is intentionally app-specific. Do not copy it into another application without an independent security review. If the organisation later standardises on a package-manager build, replace this adapter with the current Microsoft `@azure/msal-browser` package and retest the authentication workflow.

## Remembered sign-in (version 16.9.0)

The 24-hour window starts from the last completed interactive Microsoft sign-in; silent token refresh does not extend it. Signing out deletes cached local credentials. Microsoft Entra security policies, Conditional Access, consent, revoked refresh tokens, browser privacy settings, and user account changes may require authentication earlier. There is no guarantee that Microsoft will accept an account for a full day without prompting.

**Security trade-off:** Local storage persists on the same browser profile after tabs and windows close. Anyone who can run JavaScript on this site in that profile may be able to read tokens; never use on a shared/untrusted device, and maintain a restrictive Content Security Policy plus vetted scripts. This site cannot enforce Microsoft organisation session policies. For a production security upgrade, prefer the official Microsoft-supported MSAL browser SDK and the organisation's approved token caching/session policy.
