window.POINT_PM_CONFIG = Object.freeze({
  buildVersion: '16.9.0-feedback-remembered-signin-r2',
  clientId: '4ebc822e-9e02-4461-bae7-0813f8df351a',
  tenantId: 'bf0ec7b5-80c4-415b-a331-b199d58e5e2d',
  redirectUri: 'https://josh-point.github.io/project-manager/',
  clientTrackerUrl: 'https://josh-point.github.io/clientprojecttracker/',
  siteHost: 'pointretail.sharepoint.com',
  sitePath: '/sites/projects',
  scopes: ['User.Read', 'Sites.ReadWrite.All'],
  groupName: 'Project Management @ PoINT Retail',

  // Sites.ReadWrite.All cannot enumerate SharePoint-group membership. The app
  // resolves these approved names to numeric SharePoint user IDs from the
  // site's hidden User Information List. Add names here when the PM group changes.
  projectManagementGroupMemberNames: [
    'Josh Stevens',
    'Siri Nallamothu'
  ]
});
