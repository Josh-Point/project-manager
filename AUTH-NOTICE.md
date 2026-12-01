# Authentication component notice

This deployment includes `msal-browser.min.js` locally so the application does not load authentication JavaScript from a third-party CDN.

The included file is a **PoINT Project Manager compatibility client**, not the Microsoft-published `@azure/msal-browser` distribution. It implements only the API surface this application uses and performs Microsoft identity platform OAuth 2.0 authorization-code flow with PKCE directly in the browser.

Security properties:

- no client secret is present;
- authorization responses are protected by random `state` and `nonce` values;
- authorization codes use an S256 PKCE challenge;
- tokens are stored in `sessionStorage` and are cleared when the browser session ends or the user signs out;
- popup transactions use same-origin `postMessage` checks;
- expired access tokens are refreshed using the Microsoft token endpoint when a refresh token is available;
- all identity and Microsoft Graph network calls still go directly to Microsoft (`login.microsoftonline.com` and `graph.microsoft.com`).

The adapter is intentionally app-specific. Do not copy it into another application without an independent security review. If the organisation later standardises on a package-manager build, replace this adapter with the current Microsoft `@azure/msal-browser` package and retest the authentication workflow.
