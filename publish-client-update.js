/* PoINT Project Manager — manual client publisher v16.6.0
 * Produces the exact snapshot and SHA-256 filename expected by
 * https://josh-point.github.io/clientprojecttracker/
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  root.PoINTClientPublisher = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const BUILD = '16.6.0';
  const DEFAULT_TRACKER_URL = 'https://josh-point.github.io/clientprojecttracker/';
  const METADATA_PREFIX = 'point.clientPublisher.published.';
  const PASSWORD_PATTERN = /^[A-HJ-NP-Z2-9]{8}$/;
  const ALLOWED_STATUS = ['Active', 'On Hold', 'Complete'];
  const panelState = new WeakMap();

  const clean = value => String(value ?? '').replace(/\s+/g, ' ').trim();
  const escapeHtml = value => String(value ?? '').replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[character]);

  // This intentionally mirrors the deployed Client Tracker 1.0.0 contract.
  function normalizeJobCode(value) {
    return String(value || '').trim().replace(/\s+/g, '').toUpperCase();
  }

  function accessKey(jobCode, password) {
    return `${normalizeJobCode(jobCode)}\n${String(password || '')}`;
  }

  async function sha256Hex(value) {
    const cryptoApi = typeof globalThis !== 'undefined' ? globalThis.crypto : null;
    if (!cryptoApi?.subtle) throw new Error('Secure browser hashing is unavailable. Open Project Manager over HTTPS.');
    const bytes = new TextEncoder().encode(String(value));
    const digest = await cryptoApi.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
  }

  async function deriveDataFileName(jobCode, password) {
    if (!normalizeJobCode(jobCode) || !String(password || '')) throw new Error('A Job Code and Project Password are required.');
    return `${await sha256Hex(accessKey(jobCode, password))}.json`;
  }

  function isIsoDate(value) {
    return /^\d{4}-\d{2}-\d{2}$/.test(String(value || '')) && !Number.isNaN(Date.parse(`${value}T00:00:00Z`));
  }

  function slug(value) {
    return clean(value).normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
      .replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 48) || 'milestone';
  }

  function publicMilestones(items) {
    const used = new Map();
    return (Array.isArray(items) ? items : []).filter(item => clean(item?.name) && isIsoDate(item?.date)).map(item => {
      const base = `client-${slug(item.name)}`;
      const count = (used.get(base) || 0) + 1;
      used.set(base, count);
      return {
        id: count === 1 ? base : `${base}-${count}`,
        name: clean(item.name),
        date: String(item.date),
        complete: Boolean(item.complete)
      };
    }).sort((a, b) => a.date.localeCompare(b.date) || a.name.localeCompare(b.name));
  }

  function safeSnapshot(input, publishedAt = new Date().toISOString()) {
    const status = ALLOWED_STATUS.includes(input?.projectStatus) ? input.projectStatus : 'Active';
    return {
      schemaVersion: 1,
      jobCode: normalizeJobCode(input?.jobCode),
      projectName: clean(input?.projectName),
      clientName: clean(input?.clientName),
      projectStatus: status,
      summary: clean(input?.summary).slice(0, 500),
      lastPublishedAt: publishedAt,
      milestones: publicMilestones(input?.milestones)
    };
  }

  function validateSnapshot(snapshot, expectedJobCode = snapshot?.jobCode) {
    const errors = [];
    if (snapshot?.schemaVersion !== 1) errors.push('Unsupported schema version.');
    if (!normalizeJobCode(snapshot?.jobCode)) errors.push('Job Code is required.');
    if (normalizeJobCode(snapshot?.jobCode) !== normalizeJobCode(expectedJobCode)) errors.push('Job Code does not match.');
    if (!clean(snapshot?.projectName)) errors.push('Project Name is required.');
    if (!snapshot?.lastPublishedAt || Number.isNaN(Date.parse(snapshot.lastPublishedAt))) errors.push('Publication time is invalid.');
    if (!ALLOWED_STATUS.includes(snapshot?.projectStatus)) errors.push('Project status is invalid.');
    if (!Array.isArray(snapshot?.milestones) || snapshot.milestones.length === 0) errors.push('At least one dated Client Facing milestone is required.');
    const ids = new Set();
    for (const [index, milestone] of (snapshot?.milestones || []).entries()) {
      if (!clean(milestone?.id)) errors.push(`Milestone ${index + 1} needs an id.`);
      if (ids.has(milestone?.id)) errors.push(`Milestone ${index + 1} has a duplicate id.`);
      ids.add(milestone?.id);
      if (!clean(milestone?.name)) errors.push(`Milestone ${index + 1} needs a name.`);
      if (!isIsoDate(milestone?.date)) errors.push(`Milestone ${index + 1} has an invalid date.`);
      if (typeof milestone?.complete !== 'boolean') errors.push(`Milestone ${index + 1} completion must be true or false.`);
    }
    return { valid: errors.length === 0, errors };
  }

  function stableProgramme(snapshot) {
    const copy = JSON.parse(JSON.stringify(snapshot));
    delete copy.lastPublishedAt;
    return JSON.stringify(copy);
  }

  async function programmeFingerprint(snapshot) {
    return sha256Hex(stableProgramme(snapshot));
  }

  function metadataKey(jobCode) { return `${METADATA_PREFIX}${normalizeJobCode(jobCode)}`; }

  function readMetadata(jobCode) {
    try { return JSON.parse(localStorage.getItem(metadataKey(jobCode)) || 'null'); } catch { return null; }
  }

  function writeMetadata(jobCode, metadata) {
    try { localStorage.setItem(metadataKey(jobCode), JSON.stringify(metadata)); } catch { /* Status is optional. */ }
  }

  function download(filename, content, type = 'application/json;charset=utf-8') {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([content], { type }));
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    setTimeout(() => { URL.revokeObjectURL(link.href); link.remove(); }, 500);
  }

  function maskedPassword(password) {
    if (!password) return 'Not set up for this project';
    return [...String(password)].map(character => /[- ]/.test(character) ? character : '•').join('');
  }

  function ensureContext(context) {
    const snapshot = safeSnapshot(context, new Date().toISOString());
    const validation = validateSnapshot(snapshot, context?.jobCode);
    if (!validation.valid) throw new Error(validation.errors.join('\n'));
    return snapshot;
  }

  function accessMessage(context, password) {
    const trackerUrl = context.trackerUrl || DEFAULT_TRACKER_URL;
    return `Hi,\n\nYou can view the current project schedule here:\n\nProject Tracker: ${trackerUrl}\nJob Code: ${normalizeJobCode(context.jobCode)}\nProject Password: ${password}`;
  }

  async function copyText(text, fallbackName) {
    try {
      await navigator.clipboard.writeText(text);
      window.alert('Client access details copied.');
    } catch {
      download(fallbackName, text, 'text/plain;charset=utf-8');
      window.alert('Clipboard access was blocked, so the access details were downloaded as a text file.');
    }
  }

  function previewWindow(snapshot, filename, trackerUrl, popup) {
    const rows = snapshot.milestones.map(item => `<tr><td>${escapeHtml(item.name)}</td><td>${escapeHtml(item.date)}</td><td>${item.complete ? 'Complete' : 'Scheduled'}</td></tr>`).join('');
    popup.document.write(`<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Client snapshot preview</title><style>body{font:14px system-ui;margin:32px;color:#15232b;background:#f5f7f8}main{max-width:900px;margin:auto;background:#fff;padding:28px;border-radius:12px}h1{margin:0 0 4px}.meta{color:#60717a;margin-bottom:20px}.note{padding:14px;background:#fff3ed;border-left:4px solid #ef6547}table{border-collapse:collapse;width:100%;margin-top:20px}th,td{border-bottom:1px solid #dbe3e7;padding:10px;text-align:left}pre{background:#f4f7f8;padding:16px;overflow:auto;border-radius:8px}a{color:#0c6073}</style><main><h1>${escapeHtml(snapshot.projectName)}</h1><div class="meta">${escapeHtml(snapshot.jobCode)} · ${escapeHtml(snapshot.clientName || 'Client project')} · ${escapeHtml(filename)}</div>${snapshot.summary ? `<p class="note">${escapeHtml(snapshot.summary)}</p>` : ''}<table><thead><tr><th>Milestone</th><th>Date</th><th>Status</th></tr></thead><tbody>${rows}</tbody></table><p><a href="${escapeHtml(trackerUrl)}">Open Client Tracker</a></p><h2>Exact JSON</h2><pre>${escapeHtml(JSON.stringify(snapshot, null, 2))}</pre></main></html>`);
    popup.document.close();
  }

  async function refreshStatus(container, context) {
    const status = container.querySelector('[data-client-publish-status]');
    if (!status) return;
    const metadata = readMetadata(context.jobCode);
    if (!metadata) {
      status.className = 'client-publish-status warn';
      status.textContent = '● Client project has not been published from this browser.';
      return;
    }
    const snapshot = safeSnapshot(context, metadata.publishedAt || new Date().toISOString());
    const fingerprint = await programmeFingerprint(snapshot);
    if (!container.isConnected) return;
    const published = new Date(metadata.publishedAt).toLocaleString('en-AU');
    const password = context.password;
    const filename = password ? await deriveDataFileName(context.jobCode, password) : '';
    if (metadata.fingerprint !== fingerprint) {
      status.className = 'client-publish-status warn';
      status.textContent = `● Unpublished project changes · Last published ${published}`;
    } else if (filename && metadata.filename !== filename) {
      status.className = 'client-publish-status warn';
      status.textContent = `● Project Password changed · Publish a new client file (last published ${published})`;
    } else {
      status.className = 'client-publish-status good';
      status.textContent = `● Client project published · ${published}`;
    }
  }

  async function handleAction(container, context, action) {
    if (action === 'setup-password') {
      if (typeof context.setupPassword !== 'function') throw new Error('Client password setup is unavailable. Reload Project Manager and try again.');
      await context.setupPassword();
      return;
    }
    if (action === 'regenerate-password') {
      if (!window.confirm('Generate a new 8-character project password?\n\nThe existing client tracker file will keep using the old access key until you publish and upload a new client JSON file.')) return;
      if (typeof context.regeneratePassword !== 'function') throw new Error('Client password regeneration is unavailable. Reload Project Manager and try again.');
      await context.regeneratePassword();
      return;
    }
    if (action === 'reveal') {
      const state = panelState.get(container) || { reveal: false };
      state.reveal = !state.reveal;
      panelState.set(container, state);
      mount(container, context, state);
      return;
    }

    const password = context.password;
    if (!password) throw new Error('Set up client access to generate the project password first.');

    if (action === 'copy') {
      await copyText(accessMessage(context, password), `${normalizeJobCode(context.jobCode)}-client-access.txt`);
      return;
    }

    if (action === 'preview') {
      const popup = window.open('', '_blank');
      if (!popup) throw new Error('Preview was blocked. Allow pop-ups for this site and try again.');
      try {
        const snapshot = ensureContext(context);
        const filename = await deriveDataFileName(context.jobCode, password);
        previewWindow(snapshot, filename, context.trackerUrl || DEFAULT_TRACKER_URL, popup);
      } catch (error) {
        popup.close();
        throw error;
      }
      return;
    }

    if (action === 'publish') {
      const publishedAt = new Date().toISOString();
      const snapshot = safeSnapshot(context, publishedAt);
      const validation = validateSnapshot(snapshot, context.jobCode);
      if (!validation.valid) throw new Error(validation.errors.join('\n'));
      const filename = await deriveDataFileName(context.jobCode, password);
      const fingerprint = await programmeFingerprint(snapshot);
      download(filename, `${JSON.stringify(snapshot, null, 2)}\n`);
      writeMetadata(context.jobCode, { publishedAt, fingerprint, filename });
      await refreshStatus(container, context);
      window.alert(`${filename} has been downloaded.\n\nUpload it to the clientprojecttracker repository's data folder.`);
    }
  }

  function mount(containerOrSelector, inputContext, existingState) {
    if (typeof document === 'undefined') return;
    const container = typeof containerOrSelector === 'string' ? document.querySelector(containerOrSelector) : containerOrSelector;
    if (!container) return;
    const context = {
      jobCode: normalizeJobCode(inputContext?.jobCode),
      projectName: clean(inputContext?.projectName),
      clientName: clean(inputContext?.clientName),
      projectStatus: ALLOWED_STATUS.includes(inputContext?.projectStatus) ? inputContext.projectStatus : 'Active',
      summary: clean(inputContext?.summary),
      milestones: Array.isArray(inputContext?.milestones) ? inputContext.milestones.map(item => ({ name: clean(item.name), date: String(item.date || ''), complete: Boolean(item.complete) })) : [],
      trackerUrl: inputContext?.trackerUrl || DEFAULT_TRACKER_URL,
      password: PASSWORD_PATTERN.test(String(inputContext?.password || '')) ? String(inputContext.password) : '',
      setupPassword: inputContext?.setupPassword,
      regeneratePassword: inputContext?.regeneratePassword
    };
    const state = existingState || panelState.get(container) || { reveal: false };
    panelState.set(container, state);
    const password = context.password;
    const passwordDisplay = state.reveal && password ? password : maskedPassword(password);
    const noMilestones = !publicMilestones(context.milestones).length;
    const unavailable = noMilestones || !password;

    container.innerHTML = `<div class="client-publisher-card"><div class="field"><label>Job code</label><div class="secret-value job">${escapeHtml(context.jobCode)}</div></div><div class="field client-password-field"><label>Project password</label><div class="secret-value">${escapeHtml(passwordDisplay)}</div></div><div class="client-publish-actions">${password ? '<button class="btn danger" type="button" data-client-action="regenerate-password">Regenerate password</button>' : '<button class="btn primary" type="button" data-client-action="setup-password">Set up client access</button>'}<button class="btn" type="button" data-client-action="reveal" ${password ? '' : 'disabled'}>${state.reveal ? 'Hide' : 'Reveal'}</button><button class="btn" type="button" data-client-action="copy" ${password ? '' : 'disabled'}>Copy Access Details</button></div><div class="client-publish-help">The 8-character password is generated securely and saved with this project in SharePoint. It remains fixed across browsers and devices until you explicitly regenerate it. It is used to derive the tracker filename and is never written into the JSON body.</div><div class="client-publish-status" data-client-publish-status>Checking publication status…</div><div class="client-publish-actions publish"><button class="btn" type="button" data-client-action="preview" ${unavailable ? 'disabled' : ''}>Preview Client View</button><button class="btn primary" type="button" data-client-action="publish" ${unavailable ? 'disabled' : ''}>Publish Client Update</button></div>${!password ? '<div class="client-publish-help warn">Set up client access to generate and save the project password.</div>' : ''}${noMilestones ? '<div class="client-publish-help warn">Add at least one dated Client Facing milestone before publishing.</div>' : ''}<div class="client-publish-help">Publishing downloads one client-safe JSON file. Upload that file to <strong>clientprojecttracker/data</strong>.</div></div>`;

    container.onclick = async event => {
      const button = event.target.closest('[data-client-action]');
      if (!button || button.disabled) return;
      const original = button.textContent;
      container.querySelectorAll('button').forEach(item => { item.disabled = true; });
      button.textContent = 'Working…';
      try { await handleAction(container, context, button.dataset.clientAction); }
      catch (error) { window.alert(error?.message || String(error)); }
      finally {
        if (container.isConnected && button.isConnected) {
          container.querySelectorAll('button').forEach(item => { item.disabled = false; });
          button.textContent = original;
        }
      }
    };
    refreshStatus(container, context).catch(() => {});
  }

  return Object.freeze({
    version: BUILD,
    mount,
    normalizeJobCode,
    accessKey,
    sha256Hex,
    deriveDataFileName,
    publicMilestones,
    safeSnapshot,
    validateSnapshot,
    stableProgramme,
    programmeFingerprint
  });
});
