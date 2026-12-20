(() => {
  'use strict';

  const config = window.POINT_PM_CONFIG;
  if (!config) throw new Error('config.js must load before graph-data-service.js.');

  const GRAPH = 'https://graph.microsoft.com/v1.0';
  const LISTS = Object.freeze({
    projects: 'PM Projects',
    milestones: 'PM Milestones',
    reviews: 'PM Reviews',
    history: 'PM Milestone History',
    templates: 'PM Templates',
    templateMilestones: 'PM Template Milestones'
  });

  const day = value => value ? String(value).slice(0, 10) : '';
  const integer = (value, fallback = 0) => Number.isFinite(Number(value)) ? Math.trunc(Number(value)) : fallback;
  const bool = value => value === true || value === 1 || value === '1' || value === 'true';
  const idOf = (fields, name) => String(fields?.[`${name}LookupId`] ?? fields?.[name]?.LookupId ?? fields?.[name] ?? '').replace(/^0$/, '');
  const addDays = (date, days) => {
    const value = new Date(`${date}T00:00:00Z`);
    if (Number.isNaN(value.getTime())) return date;
    value.setUTCDate(value.getUTCDate() + Number(days || 0));
    return value.toISOString().slice(0, 10);
  };
  const diffDays = (from, to) => {
    const a = new Date(`${from}T00:00:00Z`), b = new Date(`${to}T00:00:00Z`);
    return Number.isNaN(a.getTime()) || Number.isNaN(b.getTime()) ? 0 : Math.round((b - a) / 86400000);
  };
  const slug = value => value.toLowerCase().trim().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 100) || `template-${Date.now()}`;
  const depToUi = value => /project start/i.test(value || '') ? 'projectStart' : /milestone/i.test(value || '') ? 'milestone' : /none/i.test(value || '') ? 'none' : '';
  const depToSp = value => value === 'projectStart' ? 'Project Start' : value === 'milestone' ? 'Milestone' : 'None';
  const CLIENT_PASSWORD_ALPHABET = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const CLIENT_PASSWORD_PATTERN = /^[A-HJ-NP-Z2-9]{8}$/;
  const CLIENT_PASSWORD_MARKER_PATTERN = /^\[\[POINT_CLIENT_PASSWORD:([A-HJ-NP-Z2-9]{8})\]\]$/;
  const PENDING_DATE_MARKER_PATTERN = /^\[\[POINT_PENDING_DATE:(\d{4}-\d{2}-\d{2})\]\]$/;
  const PENDING_DATE_COLUMNS = ['PendingProposedDate', 'PendingDate', 'ProposedDate'];

  function generateClientPassword() {
    if (!window.crypto?.getRandomValues) throw new GraphError('Secure password generation is unavailable. Open Project Manager over HTTPS.');
    const bytes = new Uint8Array(8);
    window.crypto.getRandomValues(bytes);
    return Array.from(bytes, value => CLIENT_PASSWORD_ALPHABET[value & 31]).join('');
  }

  function stripClientPasswordMarker(notes) {
    return String(notes || '').split(/\r?\n/).filter(line => !CLIENT_PASSWORD_MARKER_PATTERN.test(line.trim())).join('\n').replace(/\s+$/, '');
  }

  function embeddedClientPassword(notes) {
    for (const line of String(notes || '').split(/\r?\n/)) {
      const match = line.trim().match(CLIENT_PASSWORD_MARKER_PATTERN);
      if (match) return match[1];
    }
    return '';
  }

  function clientPasswordFromFields(fields) {
    for (const value of [fields?.ClientAccessPassword, fields?.ClientAccessSecretId]) {
      const password = String(value || '').trim();
      if (CLIENT_PASSWORD_PATTERN.test(password)) return password;
    }
    return embeddedClientPassword(fields?.InternalNotes);
  }

  function internalNotesWithPassword(notes, password) {
    const visible = stripClientPasswordMarker(notes);
    const marker = `[[POINT_CLIENT_PASSWORD:${password}]]`;
    return visible ? `${visible}\n${marker}` : marker;
  }

  function stripPendingDateMarker(notes) {
    return String(notes || '').split(/\r?\n/).filter(line => !PENDING_DATE_MARKER_PATTERN.test(line.trim())).join('\n').replace(/\s+$/, '');
  }

  function embeddedPendingDate(notes) {
    for (const line of String(notes || '').split(/\r?\n/)) {
      const match = line.trim().match(PENDING_DATE_MARKER_PATTERN);
      if (match) return match[1];
    }
    return '';
  }

  function pendingDateFromFields(fields) {
    for (const column of PENDING_DATE_COLUMNS) {
      const value = day(fields?.[column]);
      if (value) return value;
    }
    return embeddedPendingDate(fields?.InternalNote);
  }

  function internalNoteWithPendingDate(notes, pendingDate) {
    const visible = stripPendingDateMarker(notes);
    if (!pendingDate) return visible;
    const marker = `[[POINT_PENDING_DATE:${pendingDate}]]`;
    return visible ? `${visible}\n${marker}` : marker;
  }

  function deriveHealth(project, milestones) {
    if (project.status === 'Closed') return { label: 'Closed', key: 'closed', reason: 'Project is closed' };
    const today = new Date().toISOString().slice(0, 10);
    const open = milestones.filter(m => !m.complete);
    const overdue = open.filter(m => m.currentDate && m.currentDate < today);
    if (overdue.length) return { label: 'Overdue', key: 'overdue', reason: `${overdue.length} open milestone${overdue.length === 1 ? ' is' : 's are'} past the accepted date` };
    const byId = new Map(milestones.map(m => [m.id, m]));
    const expected = m => {
      if (m.dependencyType === 'none') return m.currentDate;
      const anchor = m.dependencyType === 'projectStart' ? project.startDate : byId.get(m.dependsOnId)?.currentDate;
      return anchor ? addDays(anchor, m.dependencyOffset) : m.currentDate;
    };
    const pressure = open.filter(m => m.locked && m.dependencyType !== 'none' && diffDays(m.currentDate, expected(m)) > 0);
    const late = open.filter(m => diffDays(m.baselineDate, m.currentDate) > 0);
    if (pressure.length) return { label: 'At Risk', key: 'at-risk', reason: `${pressure.length} locked milestone${pressure.length === 1 ? ' has' : 's have'} schedule pressure` };
    if (late.length) return { label: 'At Risk', key: 'at-risk', reason: `${late.length} open milestone${late.length === 1 ? ' is' : 's are'} later than baseline` };
    return { label: 'On Track', key: 'on-track', reason: 'No overdue milestones or accepted baseline delay' };
  }

  class GraphError extends Error {
    constructor(message, status = 0, details = null) {
      super(message);
      this.name = 'GraphError';
      this.status = status;
      this.details = details;
    }
  }

  class DirectGraphDataService {
    constructor() {
      this.msal = null;
      this.initPromise = null;
      this.initialized = false;
      this.account = null;
      this.siteId = '';
      this.listCatalog = null;
      this.listIds = new Map();
      this.columnNames = new Map();
      this.teamCache = [];
      this.actorLookupId = '';
      this.currentProfile = null;
    }

    async init() {
      if (this.initialized && this.msal) return this.account;
      if (this.initPromise) return this.initPromise;

      this.initPromise = this.initializeMsal();
      try {
        return await this.initPromise;
      } catch (error) {
        this.msal = null;
        this.account = null;
        this.initialized = false;
        this.initPromise = null;
        throw error;
      }
    }

    async initializeMsal() {
      if (!window.msal?.PublicClientApplication) {
        throw new Error('The locally bundled Microsoft sign-in component did not load. Re-upload every file from the replacement package, then reload the page.');
      }
      for (const key of ['clientId', 'tenantId', 'redirectUri', 'siteHost', 'sitePath']) {
        if (!config[key]) throw new Error(`Project Manager configuration is missing '${key}'. Replace config.js with the supplied file.`);
      }

      const instance = new window.msal.PublicClientApplication({
        auth: {
          clientId: config.clientId,
          authority: `https://login.microsoftonline.com/${config.tenantId}`,
          redirectUri: config.redirectUri,
          postLogoutRedirectUri: config.redirectUri,
          navigateToLoginRequestUrl: false
        },
        cache: { cacheLocation: 'localStorage', storeAuthStateInCookie: false },
        system: { allowNativeBroker: false }
      });

      this.msal = instance;
      if (typeof instance.initialize === 'function') await instance.initialize();
      const redirect = await instance.handleRedirectPromise();
      const accounts = instance.getAllAccounts();
      this.account = redirect?.account || instance.getActiveAccount?.() || accounts[0] || null;
      if (this.account) instance.setActiveAccount(this.account);
      this.initialized = true;
      return this.account;
    }

    isSignedIn() { return Boolean(this.account && this.msal?.getAllAccounts()?.length); }
    getAccount() { return this.isSignedIn() ? this.account : null; }
    generateClientPassword() { return generateClientPassword(); }

    async signIn() {
      await this.init();
      if (!this.msal || !this.initialized) throw new Error('Microsoft sign-in is not ready. Reload the page and try again.');

      const request = { scopes: config.scopes, redirectUri: config.redirectUri, prompt: 'select_account' };
      try {
        const response = await this.msal.loginPopup(request);
        if (!response?.account) throw new Error('Microsoft sign-in completed but no account was returned.');
        this.account = response.account;
        this.msal.setActiveAccount(this.account);
        return this.account;
      } catch (error) {
        const code = String(error?.errorCode || '').toLowerCase();
        const message = String(error?.message || '').toLowerCase();
        const popupUnavailable = /popup_window_error|empty_window_error|block_nested_popups/.test(code) || /popup (?:was )?blocked|window\.open/.test(message);
        if (popupUnavailable) {
          await this.msal.loginRedirect(request);
          return null;
        }
        throw error;
      }
    }

    async signOut() {
      await this.init();
      if (!this.account) return;
      await this.msal.logoutRedirect({ account: this.account, postLogoutRedirectUri: config.redirectUri });
    }

    async accessToken() {
      await this.init();
      if (!this.isSignedIn()) { this.account = null; throw new GraphError('Your 24-hour session has ended. Sign in with Microsoft to continue.', 401); }
      const request = { account: this.account, scopes: config.scopes };
      try {
        return (await this.msal.acquireTokenSilent(request)).accessToken;
      } catch (error) {
        if (error instanceof window.msal.InteractionRequiredAuthError || /interaction_required|consent_required|login_required/i.test(error?.errorCode || '')) {
          const response = await this.msal.acquireTokenPopup(request);
          this.account = response.account || this.account;
          return response.accessToken;
        }
        throw error;
      }
    }

    async graph(method, pathOrUrl, payload, headers = {}) {
      const url = /^https?:/i.test(pathOrUrl) ? pathOrUrl : `${GRAPH}${pathOrUrl}`;
      const response = await fetch(url, {
        method,
        headers: {
          authorization: `Bearer ${await this.accessToken()}`,
          accept: 'application/json',
          ...(payload === undefined ? {} : { 'content-type': 'application/json' }),
          ...headers
        },
        body: payload === undefined ? undefined : JSON.stringify(payload)
      });
      const raw = await response.text();
      let parsed = null;
      if (raw) { try { parsed = JSON.parse(raw); } catch { parsed = raw; } }
      if (!response.ok) {
        const message = parsed?.error?.message || parsed?.['odata.error']?.message?.value || `${response.status} ${response.statusText}`;
        if (response.status === 401) throw new GraphError('Your Microsoft session expired. Sign in again.', 401, parsed);
        if (response.status === 403) throw new GraphError('Microsoft Graph denied this action. Confirm Sites.ReadWrite.All consent and your SharePoint site permissions.', 403, parsed);
        throw new GraphError(message, response.status, parsed);
      }
      return parsed;
    }

    async allPages(pathOrUrl) {
      const output = [];
      let next = pathOrUrl;
      while (next) {
        const page = await this.graph('GET', next);
        output.push(...(page?.value || []));
        next = page?.['@odata.nextLink'] || '';
      }
      return output;
    }

    async getSiteId() {
      if (this.siteId) return this.siteId;
      const site = await this.graph('GET', `/sites/${config.siteHost}:${config.sitePath}?$select=id,displayName,webUrl`);
      this.siteId = site.id;
      return this.siteId;
    }

    async lists() {
      if (this.listCatalog) return this.listCatalog;
      const siteId = await this.getSiteId();
      this.listCatalog = await this.allPages(`/sites/${siteId}/lists?$top=999&$select=id,displayName,webUrl,system`);
      return this.listCatalog;
    }

    async getListId(displayName) {
      if (this.listIds.has(displayName)) return this.listIds.get(displayName);
      const found = (await this.lists()).find(x => x.displayName === displayName);
      if (!found) throw new GraphError(`Required SharePoint list '${displayName}' was not found on ${config.siteHost}${config.sitePath}.`);
      this.listIds.set(displayName, found.id);
      return found.id;
    }

    async columns(listName) {
      if (this.columnNames.has(listName)) return this.columnNames.get(listName);
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      const columns = await this.allPages(`/sites/${siteId}/lists/${listId}/columns?$top=999&$select=name,displayName,readOnly,hidden`);
      const names = new Set(columns.map(c => c.name));
      this.columnNames.set(listName, names);
      return names;
    }

    async sanitiseFields(listName, fields) {
      const names = await this.columns(listName);
      return Object.fromEntries(Object.entries(fields).filter(([key, value]) => {
        if (value === undefined) return false;
        const base = key.endsWith('LookupId') ? key.slice(0, -8) : key;
        return names.has(base) || names.has(key);
      }));
    }

    async clientPasswordFields(password, currentFields = {}, visibleNotes) {
      if (!CLIENT_PASSWORD_PATTERN.test(String(password || ''))) throw new GraphError('A project password must be exactly 8 generated characters.');
      const names = await this.columns(LISTS.projects);
      const notes = visibleNotes === undefined ? currentFields.InternalNotes : visibleNotes;
      const cleanNotes = stripClientPasswordMarker(notes);
      if (names.has('ClientAccessPassword')) return { ClientAccessPassword: password, InternalNotes: cleanNotes };
      if (names.has('ClientAccessSecretId')) return { ClientAccessSecretId: password, InternalNotes: cleanNotes };
      // The working SharePoint schema has no dedicated plaintext-password column.
      // Keep the credential on the project item in a reserved InternalNotes marker,
      // while projectFrom() removes that marker from normal internal-note content.
      return { InternalNotes: internalNotesWithPassword(notes, password) };
    }

    async pendingDateFields(pendingDate, currentFields = {}, visibleNote) {
      if (pendingDate && !/^\d{4}-\d{2}-\d{2}$/.test(String(pendingDate))) throw new GraphError('A pending milestone date must use YYYY-MM-DD format.');
      const names = await this.columns(LISTS.milestones);
      const note = visibleNote === undefined ? currentFields.InternalNote : visibleNote;
      const cleanNote = stripPendingDateMarker(note);
      for (const column of PENDING_DATE_COLUMNS) {
        if (names.has(column)) return { [column]: pendingDate || null, InternalNote: cleanNote };
      }
      // The current list has no dedicated pending-date column. Keep the proposal
      // in a reserved InternalNote marker while milestoneFrom() hides the marker
      // from normal note content. This persists drafts without a schema change.
      return { InternalNote: internalNoteWithPendingDate(note, pendingDate) };
    }

    async items(listName) {
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      return this.allPages(`/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=999`);
    }

    async item(listName, id) {
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      return this.graph('GET', `/sites/${siteId}/lists/${listId}/items/${id}?$expand=fields`);
    }

    async create(listName, fields) {
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      const clean = await this.sanitiseFields(listName, fields);
      return this.graph('POST', `/sites/${siteId}/lists/${listId}/items`, { fields: clean });
    }

    async update(listName, id, fields, etag = '*') {
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      const clean = await this.sanitiseFields(listName, fields);
      if (!Object.keys(clean).length) return null;
      return this.graph('PATCH', `/sites/${siteId}/lists/${listId}/items/${id}/fields`, clean, { 'if-match': etag || '*' });
    }

    async remove(listName, id, etag = '*') {
      const siteId = await this.getSiteId(), listId = await this.getListId(listName);
      await this.graph('DELETE', `/sites/${siteId}/lists/${listId}/items/${id}`, undefined, { 'if-match': etag });
    }

    collectPeople(rows) {
      const people = new Map();
      const add = (id, displayName, email = '') => {
        id = String(id || '').replace(/^0$/, '');
        if (!id || !displayName) return;
        const existing = people.get(id) || {};
        people.set(id, { id, displayName: displayName || existing.displayName, email: email || existing.email || '' });
      };
      for (const row of rows) {
        const f = row.fields || {};
        add(f.AuthorLookupId, row.createdBy?.user?.displayName || f.Author, row.createdBy?.user?.email || '');
        add(f.EditorLookupId, row.lastModifiedBy?.user?.displayName || f.Editor, row.lastModifiedBy?.user?.email || '');
        add(f.AccountManagerLookupId, f.AccountManager, '');
        add(f.ProjectManagerLookupId, f.ProjectManager, '');
        add(f.BaselineApprovedByLookupId, f.BaselineApprovedBy, '');
        add(f.ClosedByLookupId, f.ClosedBy, '');
        add(f.ReviewedByLookupId, f.ReviewedBy, '');
        add(f.ChangedByLookupId, f.ChangedBy, '');
      }
      return people;
    }

    async userInformationPeople() {
      const candidates = (await this.lists()).filter(x => /user information list|site user info/i.test(x.displayName || ''));
      for (const list of candidates) {
        try {
          const siteId = await this.getSiteId();
          const rows = await this.allPages(`/sites/${siteId}/lists/${list.id}/items?$expand=fields&$top=999`);
          const people = [];
          for (const row of rows) {
            const f = row.fields || {};
            const displayName = f.Title || f.Name || '';
            const email = f.EMail || f.Email || f.UserName || '';
            if (displayName && email && !/#ext#|app@sharepoint|system account/i.test(`${email} ${displayName}`)) people.push({ id: String(row.id), displayName, email });
          }
          if (people.length) return people;
        } catch { /* fall back to people referenced by list items */ }
      }
      return [];
    }

    async getProfile() {
      if (this.currentProfile) return this.currentProfile;
      this.currentProfile = await this.graph('GET', '/me?$select=id,displayName,mail,userPrincipalName');
      return this.currentProfile;
    }

    async buildTeam(allRows, projectRows) {
      const referenced = this.collectPeople(allRows);
      for (const person of await this.userInformationPeople()) referenced.set(person.id, person);
      const profile = await this.getProfile();
      const email = String(profile.mail || profile.userPrincipalName || this.account?.username || '').toLowerCase();
      const displayName = profile.displayName || this.account?.name || email;
      const current = [...referenced.values()].find(p => String(p.email || '').toLowerCase() === email) || [...referenced.values()].find(p => p.displayName === displayName);
      if (current) this.actorLookupId = current.id;

      const configuredNames = new Set(config.projectManagementGroupMemberNames || []);
      const usedIds = new Set(projectRows.flatMap(row => [idOf(row.fields, 'AccountManager'), idOf(row.fields, 'ProjectManager')]).filter(Boolean));
      const team = [...referenced.values()].filter(person => configuredNames.has(person.displayName) || usedIds.has(person.id) || person.id === this.actorLookupId);
      team.sort((a, b) => a.displayName.localeCompare(b.displayName));
      this.teamCache = team;
      return team;
    }

    async actorId() {
      if (this.actorLookupId) return this.actorLookupId;
      if (!this.teamCache.length) await this.bootstrap();
      if (this.actorLookupId) return this.actorLookupId;
      throw new GraphError('Your SharePoint person ID could not be resolved. Open the Projects SharePoint site once, then reload this page.');
    }

    dependencyType(fields, lookupName) {
      const explicit = depToUi(fields.DependencyType);
      if (explicit) return explicit;
      return idOf(fields, lookupName) ? 'milestone' : 'projectStart';
    }

    projectFrom(item, team) {
      const f = item.fields || {}, accountId = idOf(f, 'AccountManager'), managerId = idOf(f, 'ProjectManager');
      return {
        id: String(item.id), etag: item.eTag || item['@odata.etag'] || '',
        jobNumber: f.JobCode || '', name: f.Title || '', client: f.ClientName || '',
        accountManagerId: accountId, accountManager: team.get(accountId)?.displayName || f.AccountManager || '',
        projectManagerId: managerId, manager: team.get(managerId)?.displayName || f.ProjectManager || '',
        startDate: day(f.StartDate), targetDate: day(f.TargetCompletion), status: f.ProjectStatus || 'Active',
        closedDate: day(f.ClosedOn), templateId: idOf(f, 'PMTemplate'), templateVersion: integer(f.TemplateVersion, 1),
        notes: stripClientPasswordMarker(f.InternalNotes), clientNote: f.ClientNote || '', clientAccessEnabled: bool(f.ClientAccessEnabled),
        clientPassword: clientPasswordFromFields(f),
        baselineApproved: bool(f.BaselineApproved), baselineApprovedAt: f.BaselineApprovedOn || '',
        baselineApprovalNote: f.BaselineApprovalNote || '', programmeHealth: f.ProgrammeHealth || 'On Track',
        createdAt: f.Created || '', createdBy: team.get(idOf(f, 'Author'))?.displayName || item.createdBy?.user?.displayName || '',
        closedBy: team.get(idOf(f, 'ClosedBy'))?.displayName || f.ClosedBy || ''
      };
    }

    milestoneFrom(item) {
      const f = item.fields || {};
      return {
        id: String(item.id), etag: item.eTag || item['@odata.etag'] || '', projectId: idOf(f, 'PMProject'),
        name: f.Title || '', category: f.MilestoneCategory || 'Internal', baselineDate: day(f.InitialBaselineDate),
        currentDate: day(f.CurrentAcceptedDate), pendingDate: pendingDateFromFields(f), complete: bool(f.IsCompleted),
        dependencyType: this.dependencyType(f, 'DependencyMilestone'), dependsOnId: idOf(f, 'DependencyMilestone') || null,
        dependencyOffset: integer(f.DependencyOffsetDays), locked: bool(f.IsLocked), sequence: integer(f.SortOrder, 10),
        internalNote: stripPendingDateMarker(f.InternalNote), clientUpdate: f.ClientUpdate || ''
      };
    }

    templateFrom(item, itemRows) {
      const f = item.fields || {}, templateId = String(item.id);
      const rows = itemRows.filter(row => idOf(row.fields, 'PMTemplate') === templateId).sort((a, b) => integer(a.fields?.SortOrder) - integer(b.fields?.SortOrder));
      const items = rows.map(row => ({
        id: String(row.id), etag: row.eTag || row['@odata.etag'] || '', name: row.fields?.Title || '',
        category: row.fields?.MilestoneCategory || 'Internal', offset: Number.isFinite(Number(row.fields?.TemplateOffsetDays)) ? integer(row.fields.TemplateOffsetDays) : null,
        dependencyType: this.dependencyType(row.fields || {}, 'DependencyTemplateMilestone'),
        dependsOnItemId: idOf(row.fields, 'DependencyTemplateMilestone') || null,
        dependencyOffset: integer(row.fields?.DependencyOffsetDays), lockedByDefault: bool(row.fields?.IsLockedByDefault),
        sequence: integer(row.fields?.SortOrder, 10), defaultClientUpdate: row.fields?.DefaultClientUpdate || ''
      }));
      const byId = new Map(items.map(x => [x.id, x])), visiting = new Set();
      const offset = itemValue => {
        if (itemValue.offset !== null) return itemValue.offset;
        if (visiting.has(itemValue.id)) return 0;
        visiting.add(itemValue.id);
        const parent = itemValue.dependsOnItemId ? byId.get(itemValue.dependsOnItemId) : null;
        itemValue.offset = itemValue.dependencyType === 'milestone' && parent ? offset(parent) + itemValue.dependencyOffset : itemValue.dependencyType === 'projectStart' ? itemValue.dependencyOffset : 0;
        visiting.delete(itemValue.id);
        return itemValue.offset;
      };
      items.forEach(offset);
      return {
        id: templateId, etag: item.eTag || item['@odata.etag'] || '', key: f.TemplateKey || '', name: f.Title || '',
        description: f.TemplateDescription || '', active: bool(f.IsActive), version: integer(f.TemplateVersion, 1), items
      };
    }

    async canDeleteMilestones() {
      // This list is a UI/workflow gate; actual deletion is ALSO enforced by SharePoint item permissions.
      // Configure 'PM Milestones' so normal editors lack Delete Items and approved users have it.
      const catalog=await this.lists();
      if(!catalog.some(x=>x.displayName==='PM Delete Approvers'))return false;
      try {
        const profile=await this.getProfile();
        const identifiers=new Set([profile.userPrincipalName,profile.mail,this.account?.username].filter(Boolean).map(x=>String(x).trim().toLowerCase()));
        const rows=await this.items('PM Delete Approvers');
        return rows.some(row=>{
          const f=row.fields||{};
          const email=String(f.Email||f.ApprovedEmail||f.UPN||'').trim().toLowerCase();
          return email&&identifiers.has(email)&&(f.Enabled===true||f.Enabled===1||String(f.Enabled).toLowerCase()==='true');
        });
      }catch(error){console.warn('Delete permission could not be verified',error);return false}
    }

    async deleteMilestone(id, options={}) {
      // Re-evaluate immediately before a destructive request: a copied API call must not bypass the UI.
      if(!await this.canDeleteMilestones())throw new GraphError('Your account is not approved to delete milestones.',403);
      const row=await this.item(LISTS.milestones,id),milestone=this.milestoneFrom(row);
      const projectRow=await this.item(LISTS.projects,milestone.projectId);
      if((projectRow.fields?.ProjectStatus||'Active')!=='Active')throw new GraphError('Reopen the project before deleting milestones.',409);
      if(options.etag&&row.eTag&&options.etag!==row.eTag)throw new GraphError('This milestone changed after you opened it. Refresh before deleting.',409);
      const allRows=await this.items(LISTS.milestones),projectRows=allRows.filter(x=>idOf(x.fields,'PMProject')===milestone.projectId);
      if(projectRows.length<=1)throw new GraphError('A project must keep at least one milestone.',409);
      if(allRows.some(x=>String(x.id)!==id&&idOf(x.fields,'DependencyMilestone')===id))throw new GraphError('Another milestone depends on this one. Reassign or remove the dependency first.',409);
      const historyRows=await this.items(LISTS.history);
      if(historyRows.some(x=>idOf(x.fields,'PMMilestone')===id))throw new GraphError('A milestone with accepted review history cannot be deleted. Preserve the audit trail.',409);
      if(milestone.pendingDate)throw new GraphError('Discard the saved pending proposal before deleting.',409);
      // Microsoft Graph executes with the user's delegated token. SharePoint must enforce Delete Items privilege.
      await this.remove(LISTS.milestones,id,row.eTag||'*');
      await this.refreshProjectDerived(milestone.projectId);
      return {deletedMilestoneId:id,projectId:milestone.projectId};
    }

    async bootstrap() {
      const [projectRows, milestoneRows, templateRows, templateItemRows, reviewRows, historyRows] = await Promise.all([
        this.items(LISTS.projects), this.items(LISTS.milestones), this.items(LISTS.templates),
        this.items(LISTS.templateMilestones), this.items(LISTS.reviews), this.items(LISTS.history)
      ]);
      const allRows = [...projectRows, ...milestoneRows, ...templateRows, ...templateItemRows, ...reviewRows, ...historyRows];
      const team = await this.buildTeam(allRows, projectRows), teamMap = new Map(team.map(member => [member.id, member]));
      const milestones = milestoneRows.map(row => this.milestoneFrom(row));
      const milestoneMap = new Map(milestones.map(m => [m.id, m]));
      const projects = projectRows.map(row => this.projectFrom(row, teamMap));
      for (const project of projects) project.health = deriveHealth(project, milestones.filter(m => m.projectId === project.id));
      const templates = templateRows.map(row => this.templateFrom(row, templateItemRows));
      const historyByReview = new Map();
      for (const row of historyRows) {
        const f = row.fields || {}, reviewId = idOf(f, 'PMReview'), milestone = milestoneMap.get(idOf(f, 'PMMilestone'));
        const changes = historyByReview.get(reviewId) || [];
        const newDate = day(f.NewAcceptedDate), baseline = milestone?.baselineDate || '';
        changes.push({
          id: String(row.id), milestoneId: idOf(f, 'PMMilestone'), milestoneName: f.Title || milestone?.name || '',
          previousDate: day(f.PreviousAcceptedDate), newDate, variance: integer(f.VarianceDays),
          baselineVariance: Number.isFinite(Number(f.BaselineVarianceDays)) ? integer(f.BaselineVarianceDays) : diffDays(baseline, newDate)
        });
        historyByReview.set(reviewId, changes);
      }
      const history = reviewRows.map(row => {
        const f = row.fields || {}, reviewerId = idOf(f, 'ReviewedBy');
        return { id: String(row.id), projectId: idOf(f, 'PMProject'), note: f.ReviewNote || '', changedAt: f.ReviewDate || '', changedBy: teamMap.get(reviewerId)?.displayName || f.ReviewedBy || reviewerId, changes: historyByReview.get(String(row.id)) || [] };
      });
      const canDeleteMilestones=await this.canDeleteMilestones();
      return { permissions:{canDeleteMilestones,deletePermissionSource:'PM Delete Approvers + SharePoint Delete Items permission'}, version: 16, site: `https://${config.siteHost}${config.sitePath}`, groupName: config.groupName, team, projects, milestones, templates, history };
    }

    validateManagerIds(accountManagerId, projectManagerId) {
      const ids = new Set(this.teamCache.map(m => m.id));
      if (!ids.has(String(accountManagerId)) || !ids.has(String(projectManagerId))) throw new GraphError(`Account Manager and Project Manager must be configured members of '${config.groupName}'. Update projectManagementGroupMemberNames in config.js if the group roster changed.`);
    }

    dependencyFields(value, lookupName) {
      if (value.dependencyType === 'milestone' && !value.dependsOnId) throw new GraphError('A milestone dependency requires a dependency milestone.');
      return {
        DependencyType: depToSp(value.dependencyType),
        [`${lookupName}LookupId`]: value.dependencyType === 'milestone' ? value.dependsOnId : null,
        DependencyOffsetDays: value.dependencyType === 'none' ? 0 : integer(value.dependencyOffset)
      };
    }

    async createProject(input) {
      this.validateManagerIds(input.accountManagerId, input.projectManagerId);
      if (!input.milestones?.length) throw new GraphError('Approve at least one milestone before creating the project.');
      const existing = await this.items(LISTS.projects);
      if (existing.some(row => String(row.fields?.JobCode || '').toLowerCase() === String(input.jobNumber).toLowerCase())) throw new GraphError(`Job code '${input.jobNumber}' already exists.`, 409);
      const actorId = await this.actorId();
      const clientPassword = generateClientPassword();
      let project = null;
      const createdMilestones = [];
      try {
        const target = input.milestones.map(m => m.currentDate).filter(Boolean).sort().at(-1) || input.startDate;
        const initialHealth = deriveHealth({ status: 'Active', startDate: input.startDate }, input.milestones);
        const passwordFields = await this.clientPasswordFields(clientPassword, {}, input.notes || '');
        project = await this.create(LISTS.projects, {
          Title: input.name, JobCode: input.jobNumber, ClientName: input.client,
          AccountManagerLookupId: input.accountManagerId, ProjectManagerLookupId: input.projectManagerId,
          ProjectStatus: 'Active', StartDate: input.startDate, TargetCompletion: target,
          PMTemplateLookupId: input.templateId, TemplateVersion: input.templateVersion,
          BaselineApproved: true, BaselineApprovedByLookupId: actorId, BaselineApprovedOn: new Date().toISOString(),
          BaselineApprovalNote: input.baselineApprovalNote || '', ProgrammeHealth: initialHealth.label,
          ClientAccessEnabled: true, ClientNote: input.clientNote || '', InternalNotes: input.notes || '',
          ClientAccessLastFour: clientPassword.slice(-4), ClientAccessRotatedAt: new Date().toISOString(),
          ClientAccessRotatedByLookupId: actorId, ...passwordFields
        });
        const ordered = [...input.milestones].sort((a, b) => a.sequence - b.sequence), clientToServer = new Map();
        for (const milestone of ordered) {
          const row = await this.create(LISTS.milestones, {
            Title: milestone.name, PMProjectLookupId: project.id, MilestoneCategory: milestone.category,
            InitialBaselineDate: milestone.baselineDate, CurrentAcceptedDate: milestone.currentDate, IsCompleted: Boolean(milestone.complete),
            DependencyType: depToSp(milestone.dependencyType), DependencyOffsetDays: milestone.dependencyType === 'none' ? 0 : integer(milestone.dependencyOffset),
            IsLocked: Boolean(milestone.locked), SortOrder: integer(milestone.sequence), SourceTemplateMilestoneId: milestone.sourceTemplateMilestoneId || ''
          });
          createdMilestones.push(row);
          if (milestone.clientId) clientToServer.set(milestone.clientId, String(row.id));
        }
        for (let i = 0; i < ordered.length; i++) {
          const source = ordered[i];
          if (source.dependencyType === 'milestone') {
            const parent = clientToServer.get(source.dependsOnId) || source.dependsOnId;
            if (!parent) throw new GraphError(`Dependency for '${source.name}' could not be resolved.`);
            await this.update(LISTS.milestones, String(createdMilestones[i].id), { DependencyMilestoneLookupId: parent });
          }
        }
        return { projectId: String(project.id), createdMilestones: createdMilestones.length };
      } catch (error) {
        for (const row of createdMilestones.reverse()) { try { await this.remove(LISTS.milestones, String(row.id)); } catch {} }
        if (project?.id) { try { await this.remove(LISTS.projects, String(project.id)); } catch {} }
        throw error;
      }
    }

    async clearTemplateRows(rows) {
      for (const row of rows) if (idOf(row.fields, 'DependencyTemplateMilestone')) await this.update(LISTS.templateMilestones, String(row.id), { DependencyTemplateMilestoneLookupId: null });
      for (const row of rows) await this.remove(LISTS.templateMilestones, String(row.id));
    }

    async saveTemplate(input, templateId = '') {
      if (!input.name?.trim() || !input.items?.length) throw new GraphError('A template requires a name and at least one milestone.');
      let template = null, replacedRows = [];
      const isNew = !templateId, createdRows = [];
      if (templateId) {
        template = await this.item(LISTS.templates, templateId);
        replacedRows = (await this.items(LISTS.templateMilestones)).filter(row => idOf(row.fields, 'PMTemplate') === templateId);
        await this.update(LISTS.templates, templateId, {
          Title: input.name.trim(), TemplateDescription: input.description || '', IsActive: input.active !== false,
          TemplateVersion: Math.max(integer(template.fields?.TemplateVersion, 1) + 1, integer(input.version, 1))
        }, template.eTag || '*');
      } else {
        const key = input.key || slug(input.name), existing = await this.items(LISTS.templates);
        if (existing.some(row => String(row.fields?.TemplateKey || '').toLowerCase() === key.toLowerCase())) throw new GraphError(`Template key '${key}' already exists.`, 409);
        template = await this.create(LISTS.templates, { Title: input.name.trim(), TemplateKey: key, TemplateDescription: input.description || '', IsActive: input.active !== false, TemplateVersion: integer(input.version, 1) });
        templateId = String(template.id);
      }
      const ordered = [...input.items].sort((a, b) => a.sequence - b.sequence), clientToServer = new Map();
      try {
        for (const milestone of ordered) {
          const row = await this.create(LISTS.templateMilestones, {
            Title: milestone.name, PMTemplateLookupId: templateId, MilestoneCategory: milestone.category,
            TemplateOffsetDays: integer(milestone.offset), DependencyType: depToSp(milestone.dependencyType),
            DependencyOffsetDays: milestone.dependencyType === 'none' ? 0 : integer(milestone.dependencyOffset),
            IsLockedByDefault: Boolean(milestone.lockedByDefault), SortOrder: integer(milestone.sequence), DefaultClientUpdate: milestone.defaultClientUpdate || ''
          });
          createdRows.push(row);
          if (milestone.clientId) clientToServer.set(milestone.clientId, String(row.id));
        }
        for (let i = 0; i < ordered.length; i++) {
          const source = ordered[i];
          if (source.dependencyType === 'milestone') {
            const parent = clientToServer.get(source.dependsOnId) || source.dependsOnId;
            if (!parent) throw new GraphError(`Dependency for '${source.name}' could not be resolved.`);
            await this.update(LISTS.templateMilestones, String(createdRows[i].id), { DependencyTemplateMilestoneLookupId: parent });
          }
        }
        if (replacedRows.length) await this.clearTemplateRows(replacedRows);
        return { templateId, itemCount: createdRows.length };
      } catch (error) {
        for (const row of createdRows.reverse()) { try { await this.remove(LISTS.templateMilestones, String(row.id)); } catch {} }
        if (isNew && template?.id) { try { await this.remove(LISTS.templates, String(template.id)); } catch {} }
        throw error;
      }
    }

    async refreshProjectDerived(projectId) {
      const projectRow = await this.item(LISTS.projects, projectId);
      const milestones = (await this.items(LISTS.milestones)).map(row => this.milestoneFrom(row)).filter(m => m.projectId === projectId)
        .sort((a, b) => a.currentDate.localeCompare(b.currentDate) || a.sequence - b.sequence || a.id.localeCompare(b.id));
      for (let i = 0; i < milestones.length; i++) if (milestones[i].sequence !== (i + 1) * 10) await this.update(LISTS.milestones, milestones[i].id, { SortOrder: (i + 1) * 10 });
      const project = this.projectFrom(projectRow, new Map());
      const health = deriveHealth(project, milestones);
      await this.update(LISTS.projects, projectId, {
        TargetCompletion: milestones.map(m => m.currentDate).filter(Boolean).sort().at(-1) || project.startDate,
        ProgrammeHealth: health.label === 'Closed' ? 'On Track' : health.label
      });
      return { health, milestones };
    }

    async assertNoCycle(milestoneId, parentId) {
      if (!parentId) return;
      const rows = (await this.items(LISTS.milestones)).map(row => this.milestoneFrom(row));
      const byId = new Map(rows.map(x => [x.id, x])), seen = new Set([milestoneId]);
      let cursor = parentId;
      while (cursor) {
        if (seen.has(cursor)) throw new GraphError('That dependency would create a circular schedule.');
        seen.add(cursor);
        cursor = byId.get(cursor)?.dependsOnId || null;
      }
    }

    async patchMilestone(id, patch) {
      const row = await this.item(LISTS.milestones, id), current = this.milestoneFrom(row);
      const dependencyType = patch.dependencyType ?? current.dependencyType;
      const dependsOnId = patch.dependsOnId === undefined ? current.dependsOnId : patch.dependsOnId;
      const dependencyOffset = patch.dependencyOffset ?? current.dependencyOffset;
      if (dependencyType === 'milestone') {
        if (!dependsOnId) throw new GraphError('Select a dependency milestone.');
        const parent = await this.item(LISTS.milestones, dependsOnId);
        if (idOf(parent.fields, 'PMProject') !== current.projectId) throw new GraphError('A dependency must belong to the same project.');
        await this.assertNoCycle(id, dependsOnId);
      }
      const fields = this.dependencyFields({ dependencyType, dependsOnId, dependencyOffset }, 'DependencyMilestone');
      if (patch.name !== undefined) fields.Title = patch.name;
      if (patch.category !== undefined) fields.MilestoneCategory = patch.category;
      if (patch.complete !== undefined) fields.IsCompleted = patch.complete;
      if (patch.locked !== undefined) fields.IsLocked = patch.locked;
      if (patch.internalNote !== undefined) Object.assign(fields, await this.pendingDateFields(current.pendingDate, row.fields || {}, patch.internalNote));
      if (patch.clientUpdate !== undefined) fields.ClientUpdate = patch.clientUpdate;
      await this.update(LISTS.milestones, id, fields, patch.etag || row.eTag || '*');
      await this.refreshProjectDerived(current.projectId);
      return this.milestoneFrom(await this.item(LISTS.milestones, id));
    }

    async savePendingDates(projectId, input = {}) {
      if (!Array.isArray(input.changes) || !input.changes.length) throw new GraphError('At least one pending milestone update is required.');
      const results = [];
      for (const change of input.changes) {
        const row = await this.item(LISTS.milestones, change.milestoneId);
        const milestone = this.milestoneFrom(row);
        if (milestone.projectId !== projectId) throw new GraphError('Every pending milestone must belong to the project.');
        if (change.expectedCurrentDate && milestone.currentDate !== change.expectedCurrentDate) throw new GraphError(`The accepted date for '${milestone.name}' changed after you opened the project. Refresh before saving the proposal.`, 409);
        const pendingDate = day(change.pendingDate);
        if (pendingDate && Number.isNaN(Date.parse(`${pendingDate}T00:00:00Z`))) throw new GraphError(`The proposed date for '${milestone.name}' is invalid.`);
        if (pendingDate && milestone.locked) throw new GraphError(`Unlock '${milestone.name}' before proposing a new date.`, 409);
        if (pendingDate === milestone.currentDate) {
          Object.assign(change, { pendingDate: '' });
        }
        const desired = pendingDate === milestone.currentDate ? '' : pendingDate;
        if (desired !== milestone.pendingDate) {
          const fields = await this.pendingDateFields(desired, row.fields || {});
          await this.update(LISTS.milestones, milestone.id, fields, row.eTag || '*');
        }
        results.push({ milestoneId: milestone.id, pendingDate: desired });
      }
      return { projectId, changes: results };
    }

    async addMilestone(projectId, input) {
      if (input.dependencyType === 'milestone') {
        const parent = await this.item(LISTS.milestones, input.dependsOnId || '');
        if (idOf(parent.fields, 'PMProject') !== projectId) throw new GraphError('A dependency must belong to the same project.');
      }
      const created = await this.create(LISTS.milestones, {
        Title: input.name, PMProjectLookupId: projectId, MilestoneCategory: input.category,
        InitialBaselineDate: input.baselineDate, CurrentAcceptedDate: input.currentDate, IsCompleted: Boolean(input.complete),
        ...this.dependencyFields(input, 'DependencyMilestone'), IsLocked: Boolean(input.locked), SortOrder: integer(input.sequence),
        SourceTemplateMilestoneId: input.sourceTemplateMilestoneId || ''
      });
      await this.refreshProjectDerived(projectId);
      return this.milestoneFrom(await this.item(LISTS.milestones, String(created.id)));
    }

    async acceptReview(projectId, input) {
      if (!input.note?.trim() || !input.changes?.length) throw new GraphError('A review note and at least one milestone change are required.');
      const actorId = await this.actorId();
      const project = await this.item(LISTS.projects, projectId);
      const rows = await Promise.all(input.changes.map(change => this.item(LISTS.milestones, change.milestoneId)));
      const current = rows.map(row => this.milestoneFrom(row));
      for (let i = 0; i < current.length; i++) {
        if (current[i].projectId !== projectId) throw new GraphError('Every changed milestone must belong to the project.');
        if (current[i].currentDate !== input.changes[i].expectedCurrentDate) throw new GraphError(`The accepted date for '${current[i].name}' changed after you opened the project. Refresh and review again.`, 409);
        if (current[i].pendingDate !== input.changes[i].newDate) throw new GraphError(`The saved pending date for '${current[i].name}' changed after you opened the project. Refresh and review again.`, 409);
        if (current[i].locked) throw new GraphError(`Unlock '${current[i].name}' before changing its accepted date.`, 409);
      }
      let review = null;
      const historyRows = [], changed = [];
      try {
        const at = new Date().toISOString();
        review = await this.create(LISTS.reviews, {
          Title: `Milestone review ${at.slice(0, 10)}`, PMProjectLookupId: projectId,
          ReviewDate: at, ReviewedByLookupId: actorId, ReviewNote: input.note.trim(), ChangeCount: input.changes.length
        });
        for (let i = 0; i < input.changes.length; i++) {
          const change = input.changes[i], milestone = current[i];
          const history = await this.create(LISTS.history, {
            Title: milestone.name, PMProjectLookupId: projectId, PMReviewLookupId: review.id, PMMilestoneLookupId: milestone.id,
            ChangeType: 'Date Changed', PreviousAcceptedDate: milestone.currentDate, NewAcceptedDate: change.newDate,
            VarianceDays: diffDays(milestone.currentDate, change.newDate), BaselineVarianceDays: diffDays(milestone.baselineDate, change.newDate),
            ChangedByLookupId: actorId, ChangedOn: at
          });
          historyRows.push(history);
          const acceptedFields = { CurrentAcceptedDate: change.newDate, ...(await this.pendingDateFields('', rows[i].fields || {})) };
          await this.update(LISTS.milestones, milestone.id, acceptedFields, rows[i].eTag || '*');
          changed.push({ row: rows[i], before: milestone.currentDate, pendingBefore: milestone.pendingDate });
        }
        await this.refreshProjectDerived(projectId);
        return { reviewId: String(review.id), changeCount: input.changes.length };
      } catch (error) {
        for (const item of changed.reverse()) { try { await this.update(LISTS.milestones, String(item.row.id), { CurrentAcceptedDate: item.before, ...(await this.pendingDateFields(item.pendingBefore, item.row.fields || {})) }, '*'); } catch {} }
        for (const item of historyRows.reverse()) { try { await this.remove(LISTS.history, String(item.id)); } catch {} }
        if (review?.id) { try { await this.remove(LISTS.reviews, String(review.id)); } catch {} }
        throw error;
      }
    }

    async patchProject(id, input) {
      const row = await this.item(LISTS.projects, id), actorId = await this.actorId();
      if (input.accountManagerId || input.projectManagerId) {
        const f = row.fields || {};
        this.validateManagerIds(input.accountManagerId || idOf(f, 'AccountManager'), input.projectManagerId || idOf(f, 'ProjectManager'));
      }
      const fields = {};
      if (input.status !== undefined) {
        fields.ProjectStatus = input.status;
        fields.ClosedOn = input.status === 'Closed' ? (input.closeDate || new Date().toISOString()) : null;
        fields.ClosedByLookupId = input.status === 'Closed' ? actorId : null;
        if (input.status === 'Closed') fields.ClientAccessEnabled = false;
      }
      if (input.accountManagerId !== undefined) fields.AccountManagerLookupId = input.accountManagerId;
      if (input.projectManagerId !== undefined) fields.ProjectManagerLookupId = input.projectManagerId;
      if (input.notes !== undefined) {
        const currentPassword = clientPasswordFromFields(row.fields || {});
        if (currentPassword) Object.assign(fields, await this.clientPasswordFields(currentPassword, row.fields || {}, input.notes));
        else fields.InternalNotes = input.notes;
      }
      if (input.clientNote !== undefined) fields.ClientNote = input.clientNote;
      if (input.clientAccessEnabled !== undefined) fields.ClientAccessEnabled = input.clientAccessEnabled;
      await this.update(LISTS.projects, id, fields, input.etag || row.eTag || '*');
      return { projectId: id };
    }

    async setClientPassword(id, input = {}) {
      const row = await this.item(LISTS.projects, id);
      const current = clientPasswordFromFields(row.fields || {});
      if (current && input.regenerate !== true) return { projectId: id, password: current, unchanged: true };
      const actorId = await this.actorId();
      let password = generateClientPassword();
      while (password === current) password = generateClientPassword();
      const fields = await this.clientPasswordFields(password, row.fields || {});
      Object.assign(fields, {
        ClientAccessEnabled: true,
        ClientAccessLastFour: password.slice(-4),
        ClientAccessRotatedAt: new Date().toISOString(),
        ClientAccessRotatedByLookupId: actorId
      });
      await this.update(LISTS.projects, id, fields, input.etag || row.eTag || '*');
      return { projectId: id, password, unchanged: false };
    }

    async deleteTemplate(id) {
      if ((await this.items(LISTS.projects)).some(row => idOf(row.fields, 'PMTemplate') === id)) throw new GraphError('This template is used by an existing project. Make it inactive instead.', 409);
      const rows = (await this.items(LISTS.templateMilestones)).filter(row => idOf(row.fields, 'PMTemplate') === id);
      await this.clearTemplateRows(rows);
      await this.remove(LISTS.templates, id);
      return null;
    }

    async request(path, options = {}) {
      if (!this.isSignedIn()) throw new GraphError('Sign in with your PoINT Microsoft 365 account.', 401);
      const method = String(options.method || 'GET').toUpperCase();
      let body = options.body;
      if (typeof body === 'string' && body) body = JSON.parse(body);
      if (method === 'GET' && path === '/api/bootstrap') return this.bootstrap();
      if (method === 'POST' && path === '/api/projects') return this.createProject(body);
      let match = path.match(/^\/api\/projects\/([^/]+)$/);
      if (method === 'PATCH' && match) return this.patchProject(match[1], body);
      match = path.match(/^\/api\/projects\/([^/]+)\/client-password$/);
      if (method === 'POST' && match) return this.setClientPassword(match[1], body || {});
      match = path.match(/^\/api\/projects\/([^/]+)\/milestones$/);
      if (method === 'POST' && match) return this.addMilestone(match[1], body);
      match = path.match(/^\/api\/projects\/([^/]+)\/pending-dates$/);
      if (method === 'PUT' && match) return this.savePendingDates(match[1], body || {});
      match = path.match(/^\/api\/projects\/([^/]+)\/reviews$/);
      if (method === 'POST' && match) return this.acceptReview(match[1], body);
      match = path.match(/^\/api\/milestones\/([^/]+)$/);
      if (method === 'PATCH' && match) return this.patchMilestone(match[1], body);
      if (method === 'DELETE' && match) return this.deleteMilestone(match[1], body || {});
      if (method === 'POST' && path === '/api/templates') return this.saveTemplate(body);
      match = path.match(/^\/api\/templates\/([^/]+)$/);
      if (method === 'PUT' && match) return this.saveTemplate(body, match[1]);
      if (method === 'DELETE' && match) return this.deleteTemplate(match[1]);
      throw new GraphError(`Unsupported application request: ${method} ${path}`);
    }
  }

  window.PoINTGraphApi = new DirectGraphDataService();
})();
