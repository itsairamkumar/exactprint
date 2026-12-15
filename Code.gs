/**
 * ExactPrint Doc Viewer — Google Apps Script backend.
 *
 * IMPORTANT: The master is a source only. All mutating functions reject its ID.
 * Deploy as "User accessing the web app" so each visitor's copy and user
 * properties belong to that visitor.
 */
const MASTER_DOC_ID = '1B0teo35RMk-AH0MGRXMUwk9SPKy4s8e-WaKOQZCMRWE'; // Master source; read/copy only.
const LOCK_TO_MASTER = true; // When true, API ignores external docId/direct overrides and only serves MASTER_DOC_ID copies.
const APP_TITLE = 'ExactPrint Doc Viewer';
const GOOGLE_DOC_MIME = 'application/vnd.google-apps.document';
const RECENTS_KEY = 'EXACTPRINT_RECENT_DOCS_V1';
const MAX_RECENTS = 40;
const TAB_LEAF_FIELDS = 'tabProperties(tabId,title,parentTabId),documentTab(documentStyle(pageSize,flipPageOrientation,marginTop,marginBottom,marginLeft,marginRight))';
const TAB_FIELDS_MASK =
  'documentStyle(pageSize,flipPageOrientation,marginTop,marginBottom,marginLeft,marginRight),tabs(' + TAB_LEAF_FIELDS +
  ',childTabs(' + TAB_LEAF_FIELDS +
  ',childTabs(' + TAB_LEAF_FIELDS +
  ',childTabs(' + TAB_LEAF_FIELDS +
  ',childTabs(' + TAB_LEAF_FIELDS + ')))))';
const TEXT_BODY_FIELDS = 'body(content(paragraph(elements(textRun(content))),table(tableRows(tableCells(content(paragraph(elements(textRun(content)))))))))';
const TEXT_TAB_LEAF = 'tabProperties(tabId,title),documentTab(' + TEXT_BODY_FIELDS + ')';
const TEXT_FIELDS_MASK =
  TEXT_BODY_FIELDS + ',tabs(' + TEXT_TAB_LEAF +
  ',childTabs(' + TEXT_TAB_LEAF +
  ',childTabs(' + TEXT_TAB_LEAF +
  ',childTabs(' + TEXT_TAB_LEAF +
  ',childTabs(' + TEXT_TAB_LEAF + ')))))';

function doGet(e) {
  const api = e && e.parameter && e.parameter.api;
  if (api) {
    try {
      const result = dispatchApi_(String(api), e.parameter || {});
      return jsonOutput_({ ok: true, data: result });
    } catch (err) {
      return jsonOutput_({ ok: false, error: safeMessage_(err) });
    }
  }
  const template = HtmlService.createTemplateFromFile('index');
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (ignored) {}
  template.appUrl = appUrl;
  return template.evaluate()
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = String(body.action || '');
    return jsonOutput_({ ok: true, data: dispatchApi_(action, body) });
  } catch (err) {
    return jsonOutput_({ ok: false, error: safeMessage_(err) });
  }
}

/** Public entry points used by google.script.run as well as the REST router. */
function bootstrap(docId, openMode, clientDocId, clientRecentIds) {
  return bootstrap_(docId, openMode, clientDocId, clientRecentIds);
}
function createCopy(sourceDocId) { return createCopy_(sourceDocId); }
function getDocument(documentId, preferredTabId) { return getDocument_(documentId, preferredTabId); }
function renameCopy(documentId, name) { return renameCopy_(documentId, name); }
function replaceAll(documentId, findText, replaceText, scope, tabId) {
  return replaceAll_(documentId, findText, replaceText, scope, tabId);
}
function exportPdf(documentId, tabId, skipTouch) { return exportPdf_(documentId, tabId, skipTouch); }
function exportPdfBatch(documentId, tabIds) { return exportPdfBatch_(documentId, tabIds); }
function exportHtml(documentId, tabId) { return exportHtml_(documentId, tabId); }
function exportHtmlBatch(documentId, tabIds) { return exportHtmlBatch_(documentId, tabIds); }
function syncRecentDocs(clientRecentIds) { return getRecentDocs_(clientRecentIds); }
function getTabText(documentId, tabId) { return getTabText_(documentId, tabId); }
function appendToTab(documentId, tabId, text) { return appendToTab_(documentId, tabId, text); }

function dispatchApi_(action, input) {
  switch (action) {
    case 'ping': return { service: APP_TITLE, version: 'rest-v1' };
    case 'bootstrap': return bootstrap_(input.docId, input.openMode, input.clientDocId, input.clientRecentIds);
    case 'createCopy': return createCopy_(input.docId || input.sourceDocId);
    case 'getDocument': return getDocument_(input.documentId, input.tabId);
    case 'renameCopy': return renameCopy_(input.documentId, input.name);
    case 'replaceAll': return replaceAll_(input.documentId, input.findText, input.replaceText, input.scope, input.tabId);
    case 'exportPdf': return exportPdf_(input.documentId, input.tabId, input.skipTouch);
    case 'exportPdfBatch': return exportPdfBatch_(input.documentId, input.tabIds);
    case 'exportHtml': return exportHtml_(input.documentId, input.tabId);
    case 'exportHtmlBatch': return exportHtmlBatch_(input.documentId, input.tabIds);
    case 'syncRecents': return getRecentDocs_(input.clientRecentIds);
    case 'getTabText': return getTabText_(input.documentId, input.tabId);
    case 'appendToTab': return appendToTab_(input.documentId, input.tabId, input.text);
    default: throw new Error('Unknown API action.');
  }
}

function extractDocId_(raw) {
  const s = String(raw == null ? '' : raw).trim();
  if (!s) return '';
  const match = s.match(/\/document\/d\/([a-zA-Z0-9_-]{10,120})/);
  if (match) return match[1];
  if (/^[a-zA-Z0-9_-]{10,120}$/.test(s)) return s;
  throw new Error('Invalid Google Doc ID or URL.');
}

function parseIdList_(raw) {
  if (Array.isArray(raw)) return raw.map(function(x) { return String(x || '').trim(); }).filter(Boolean);
  return String(raw || '').split(',').map(function(x) { return x.trim(); }).filter(Boolean);
}

function buildVisitorRecents_(clientRecentIds, activeEntry, email, targetSourceId) {
  const ids = parseIdList_(clientRecentIds).filter(function(id) {
    return id && id !== MASTER_DOC_ID && (!activeEntry || id !== activeEntry.id);
  }).slice(0, 19);
  const out = activeEntry ? [activeEntry] : [];
  for (let i = 0; i < ids.length; i++) {
    const file = checkOwnedDoc_(ids[i], email);
    if (!file) continue;
    if (LOCK_TO_MASTER && file.sourceId && file.sourceId !== MASTER_DOC_ID) continue;
    out.push({
      id: file.id,
      name: file.name,
      url: file.url,
      sourceId: file.sourceId || targetSourceId,
      lastOpened: ''
    });
  }
  return out;
}

function openMasterReadOnly_(sourceId, email, recentDocsList) {
  const masterFile = requireReadableDoc_(sourceId);
  let activeDoc = null;
  let docError = '';
  try {
    activeDoc = buildDocumentPayload_(masterFile, null, true);
  } catch (err) {
    docError = safeMessage_(err);
  }
  return {
    recentDocs: recentDocsList || [],
    activeDocumentId: masterFile.id,
    newCopy: false,
    isMasterView: true,
    activeDoc: activeDoc,
    docError: docError,
    userEmail: email
  };
}

function bootstrap_(docId, openMode, clientDocId, clientRecentIds) {
  const requestedId = LOCK_TO_MASTER ? '' : extractDocId_(docId);
  const effectiveMode = LOCK_TO_MASTER ? 'copy' : openMode;
  const targetSourceId = requestedId || MASTER_DOC_ID;
  if (!targetSourceId || targetSourceId === 'YOUR_MASTER_DOC_ID') {
    throw new Error('Provide a Google Doc ID or configure MASTER_DOC_ID in Code.gs.');
  }
  const email = (Session.getEffectiveUser().getEmail() || '').toLowerCase();

  // Per-visitor bootstrap: each external visitor/browser gets its own shared copy of MASTER_DOC_ID.
  const hasClientScope = clientDocId !== undefined && clientDocId !== null;
  if (hasClientScope) {
    const cleanClientId = String(clientDocId || '').trim();
    if (cleanClientId && cleanClientId !== MASTER_DOC_ID) {
      const owned = checkOwnedDoc_(cleanClientId, email);
      const validSource = owned && (!LOCK_TO_MASTER || !owned.sourceId || owned.sourceId === MASTER_DOC_ID);
      if (validSource) {
        ensureCopyEditorShare_(owned.id);
        const activeEntry = {
          id: owned.id,
          name: owned.name,
          url: owned.url,
          sourceId: owned.sourceId || targetSourceId,
          lastOpened: new Date().toISOString()
        };
        const visitorRecents = buildVisitorRecents_(clientRecentIds, activeEntry, email, targetSourceId);
        let activeDoc = null;
        let docError = '';
        try {
          activeDoc = buildDocumentPayload_(owned, null);
        } catch (err) {
          docError = safeMessage_(err);
        }
        return {
          recentDocs: visitorRecents,
          activeDocumentId: owned.id,
          newCopy: false,
          activeDoc: activeDoc,
          docError: docError,
          userEmail: email
        };
      }
    }

    const visitorRecents = buildVisitorRecents_(clientRecentIds, null, email, targetSourceId);
    return openMasterReadOnly_(targetSourceId, email, visitorRecents);
  }

  const stored = readRecentProperty_();
  let activeFile = null;
  let activeEntry = null;
  const remaining = [];

  if (effectiveMode === 'direct' && requestedId && requestedId !== MASTER_DOC_ID) {
    const directFile = checkOwnedDoc_(requestedId, email);
    if (directFile) {
      activeFile = directFile;
      activeEntry = {
        id: directFile.id,
        name: directFile.name,
        url: directFile.url,
        sourceId: requestedId,
        lastOpened: new Date().toISOString()
      };
      addRecent_(activeEntry);
      const updatedRecents = readRecentProperty_();
      let activeDoc = null;
      let docError = '';
      try {
        activeDoc = buildDocumentPayload_(activeFile, null);
      } catch (err) {
        docError = safeMessage_(err);
      }
      return {
        recentDocs: updatedRecents,
        activeDocumentId: activeEntry.id,
        newCopy: false,
        activeDoc: activeDoc,
        docError: docError
      };
    }
  }

  for (let i = 0; i < stored.length; i++) {
    const item = stored[i];
    const matchesTarget = LOCK_TO_MASTER
      ? (item.sourceId === MASTER_DOC_ID || item.id === MASTER_DOC_ID)
      : (!requestedId || item.sourceId === targetSourceId || item.id === targetSourceId);
    if (!activeFile && matchesTarget) {
      const checked = checkOwnedDoc_(item.id, email);
      if (checked) {
        activeFile = checked;
        activeEntry = {
          id: checked.id,
          name: checked.name,
          url: checked.url,
          sourceId: item.sourceId || targetSourceId,
          lastOpened: new Date().toISOString()
        };
        remaining.push(activeEntry);
      }
    } else {
      remaining.push(item);
    }
  }

  if (!activeFile) {
    return openMasterReadOnly_(targetSourceId, email, remaining);
  }

  ensureCopyEditorShare_(activeFile.id);
  // Move active doc to the top with updated timestamp in a single write.
  remaining.sort(function(a, b) { return String(b.lastOpened || '').localeCompare(String(a.lastOpened || '')); });
  writeRecentProperty_(remaining);

  let activeDoc = null;
  let docError = '';
  try {
    activeDoc = buildDocumentPayload_(activeFile, null);
  } catch (err) {
    docError = safeMessage_(err);
  }

  return {
    recentDocs: remaining,
    activeDocumentId: activeEntry.id,
    newCopy: false,
    activeDoc: activeDoc,
    docError: docError,
    userEmail: email
  };
}

function ensureCopyEditorShare_(fileId) {
  if (!fileId || fileId === MASTER_DOC_ID) return;
  if (getCachedJson_('shared_v2_editor_' + fileId)) return;
  try {
    Drive.Permissions.create({ role: 'writer', type: 'anyone' }, fileId, { supportsAllDrives: true });
    putCachedJson_('shared_v2_editor_' + fileId, { ok: true }, 300);
    return;
  } catch (ignored) {}
  try {
    Drive.Permissions.update({ role: 'writer' }, fileId, 'anyoneWithLink', { supportsAllDrives: true });
    putCachedJson_('shared_v2_editor_' + fileId, { ok: true }, 300);
    return;
  } catch (ignored) {}
  try {
    DriveApp.getFileById(fileId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    putCachedJson_('shared_v2_editor_' + fileId, { ok: true }, 300);
  } catch (ignored) {}
}

function createCopy_(sourceDocId) {
  const sourceId = (LOCK_TO_MASTER ? '' : extractDocId_(sourceDocId)) || MASTER_DOC_ID;
  if (!sourceId || sourceId === 'YOUR_MASTER_DOC_ID') {
    throw new Error('Provide a Google Doc ID or set MASTER_DOC_ID in Code.gs before deploying.');
  }
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy');
  const activeEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
  try {
    const baseMeta = Drive.Files.get(sourceId, {
      fields: 'id,name,trashed,mimeType,capabilities(canCopy)',
      supportsAllDrives: true
    });
    if (!baseMeta || baseMeta.trashed || baseMeta.mimeType !== GOOGLE_DOC_MIME) {
      throw new Error('The specified document is not an available Google Doc.');
    }
    if (baseMeta.capabilities && baseMeta.capabilities.canCopy === false) {
      throw new Error('Copying is disabled on the Master Google Doc. Ask the owner to allow viewers to make a copy.');
    }
    const baseName = sourceId === MASTER_DOC_ID ? 'SSC ALL DOCS' : baseMeta.name;
    const defaultName = baseName + ' - ' + stamp;
    let copyId = '';
    let copyName = defaultName;
    let copyUrl = '';
    try {
      const copied = Drive.Files.copy({
        name: defaultName,
        appProperties: { exactPrintCopy: '1', sourceId: sourceId }
      }, sourceId, { fields: 'id,name,webViewLink', supportsAllDrives: true });
      copyId = copied.id;
      copyName = copied.name || defaultName;
      copyUrl = copied.webViewLink || ('https://docs.google.com/document/d/' + encodeURIComponent(copyId) + '/edit');
    } catch (driveCopyErr) {
      const source = DriveApp.getFileById(sourceId);
      const copy = source.makeCopy(defaultName);
      copyId = copy.getId();
      copyName = copy.getName();
      copyUrl = copy.getUrl();
      try {
        Drive.Files.update({ appProperties: { exactPrintCopy: '1', sourceId: sourceId } }, copyId);
      } catch (ignored) {}
    }

    ensureCopyEditorShare_(copyId);
    putCachedJson_('owned_' + copyId, { id: copyId, name: copyName, url: copyUrl }, 300);
    addRecent_({
      id: copyId,
      name: copyName,
      url: copyUrl,
      sourceId: sourceId,
      lastOpened: new Date().toISOString()
    });
    let activeDoc = null;
    const cachedSourceTabs = getCachedJson_('tabs_v3_' + sourceId);
    if (cachedSourceTabs && cachedSourceTabs.length) {
      putCachedJson_('tabs_v3_' + copyId, cachedSourceTabs, 300);
      activeDoc = {
        id: copyId, name: copyName, url: copyUrl,
        isMaster: false,
        tabs: cachedSourceTabs,
        activeTabId: cachedSourceTabs[0].id,
        previewUrl: 'https://docs.google.com/document/d/' + encodeURIComponent(copyId) + '/preview'
      };
    } else {
      try {
        activeDoc = buildDocumentPayload_({ id: copyId, name: copyName, url: copyUrl }, null, true);
      } catch (ignored) {}
    }
    return { id: copyId, name: copyName, url: copyUrl, defaultName: defaultName, sourceId: sourceId, activeDoc: activeDoc };
  } catch (err) {
    const rawMsg = safeMessage_(err);
    if (/not found|insufficient|permission|forbidden|unauthorized|403|404/i.test(rawMsg)) {
      const acct = activeEmail ? ' (' + activeEmail + ')' : '';
      throw new Error('Access denied: You need Viewer permission on the Master Google Doc' + acct + '. Ask the owner to share the Master Doc with you.');
    }
    throw new Error('Could not create a personal copy. ' + rawMsg);
  }
}

function getDocument_(documentId, preferredTabId) {
  const file = requireReadableDoc_(documentId);
  if (!file.isMaster) {
    ensureCopyEditorShare_(file.id);
    touchRecent_(file.id, file);
  }
  return buildDocumentPayload_(file, preferredTabId, Boolean(file.isMaster));
}

function fetchDocMetadata_(fileId) {
  try {
    return Docs.Documents.get(fileId, { includeTabsContent: true, fields: TAB_FIELDS_MASK });
  } catch (fieldsErr) {
    try {
      return Docs.Documents.get(fileId, {
        includeTabsContent: true,
        fields: 'documentStyle,tabs(tabProperties,documentTab(documentStyle),childTabs(tabProperties,documentTab(documentStyle)))'
      });
    } catch (simpleErr) {
      return Docs.Documents.get(fileId, { includeTabsContent: true });
    }
  }
}

function getCachedJson_(key) {
  try {
    const raw = CacheService.getUserCache().get(key);
    return raw ? JSON.parse(raw) : null;
  } catch (ignored) {
    return null;
  }
}

function putCachedJson_(key, value, ttlSeconds) {
  try {
    const raw = JSON.stringify(value);
    if (raw.length < 95000) {
      CacheService.getUserCache().put(key, raw, ttlSeconds || 300);
    }
  } catch (ignored) {}
}

function invalidateDocCache_(id) {
  try {
    CacheService.getUserCache().removeAll(['owned_' + id, 'tabs_v3_' + id, 'synced_v3_' + id]);
  } catch (ignored) {}
}

function buildDocumentPayload_(file, preferredTabId) {
  try {
    const cacheKey = 'tabs_v3_' + file.id;
    let tabs = getCachedJson_(cacheKey);
    if (!tabs || !tabs.length) {
      const doc = fetchDocMetadata_(file.id);
      tabs = [];
      (doc.tabs || []).forEach(function(tab) { flattenTab_(tab, tabs); });
      // Legacy/single-tab documents can omit the tabs collection.
      if (!tabs.length) {
        const meta = extractStyleMeta_(doc.documentStyle);
        tabs.push({
          id: 'legacy',
          title: 'Document',
          parentTabId: null,
          depth: 0,
          orientation: meta.orientation,
          width: meta.width,
          height: meta.height,
          widthIn: meta.widthIn,
          heightIn: meta.heightIn,
          marginsIn: meta.marginsIn
        });
      }
      putCachedJson_(cacheKey, tabs, 300);
    }
    const selected = tabs.some(function(t) { return t.id === preferredTabId; }) ? preferredTabId : tabs[0].id;
    return {
      id: file.id, name: file.name, url: file.url,
      isMaster: file.id === MASTER_DOC_ID,
      tabs: tabs, activeTabId: selected,
      previewUrl: 'https://docs.google.com/document/d/' + encodeURIComponent(file.id) + '/preview'
    };
  } catch (err) {
    throw new Error('Could not read document tabs. Enable the Google Docs API advanced service and API in the Cloud project. ' + safeMessage_(err));
  }
}

function collectTabStyles_(doc) {
  const byId = {};
  let firstStyle = null;
  function walk(tab) {
    const props = tab && tab.tabProperties ? tab.tabProperties : {};
    const dt = tab && tab.documentTab ? tab.documentTab : {};
    const style = dt.documentStyle || {};
    if (!firstStyle) firstStyle = style;
    if (props.tabId) byId[props.tabId] = style;
    (tab.childTabs || []).forEach(walk);
  }
  (doc && doc.tabs ? doc.tabs : []).forEach(walk);
  const isLegacy = Object.keys(byId).length === 0;
  if (isLegacy && doc && doc.documentStyle) {
    firstStyle = doc.documentStyle;
  }
  return { byId: byId, firstStyle: firstStyle || (doc && doc.documentStyle) || null, isLegacy: isLegacy };
}

function dimKey_(dim) {
  if (!dim || dim.magnitude == null) return '';
  return Number(dimToInches_(dim, 0)).toFixed(3);
}

function buildStyleSyncRequest_(copyStyle, masterStyle, tabId) {
  if (!masterStyle) return null;
  const cs = copyStyle || {};
  const ms = masterStyle || {};
  const docStyle = {};
  const fields = [];

  const msSize = ms.pageSize;
  const csSize = cs.pageSize;
  if (msSize && msSize.width && msSize.height) {
    if (
      !csSize || !csSize.width || !csSize.height ||
      dimKey_(csSize.width) !== dimKey_(msSize.width) ||
      dimKey_(csSize.height) !== dimKey_(msSize.height)
    ) {
      docStyle.pageSize = { width: msSize.width, height: msSize.height };
      fields.push('pageSize');
    }
  }

  const msFlip = Boolean(ms.flipPageOrientation);
  const csFlip = Boolean(cs.flipPageOrientation);
  if (msFlip !== csFlip) {
    docStyle.flipPageOrientation = msFlip;
    fields.push('flipPageOrientation');
  }

  const defaultMarginDim = { magnitude: 72, unit: 'PT' };
  ['marginTop', 'marginBottom', 'marginLeft', 'marginRight'].forEach(function(k) {
    const csNorm = dimKey_(cs[k] || defaultMarginDim);
    const msNorm = dimKey_(ms[k] || defaultMarginDim);
    if (csNorm !== msNorm) {
      docStyle[k] = (ms[k] && ms[k].magnitude != null) ? ms[k] : defaultMarginDim;
      fields.push(k);
    }
  });

  if (!fields.length) return null;
  const req = {
    documentStyle: docStyle,
    fields: fields.join(',')
  };
  if (tabId) req.tabId = tabId;
  return { updateDocumentStyle: req };
}

function getMasterStyleMap_() {
  const key = 'master_styles_v2_' + MASTER_DOC_ID;
  const cached = getCachedJson_(key);
  if (cached && (cached.firstStyle || Object.keys(cached.byId || {}).length)) return cached;
  const masterDoc = fetchDocMetadata_(MASTER_DOC_ID);
  const master = collectTabStyles_(masterDoc);
  if (master && (master.firstStyle || Object.keys(master.byId || {}).length)) {
    putCachedJson_(key, master, 300);
  }
  return master;
}

function getMasterTabStyleMeta_(tabId) {
  try {
    const master = getMasterStyleMap_();
    if (!master) return null;
    const raw = (tabId && tabId !== 'all' && tabId !== 'legacy' && master.byId && master.byId[tabId])
      ? master.byId[tabId]
      : master.firstStyle;
    return extractStyleMeta_(raw);
  } catch (ignored) {
    return null;
  }
}

function masterStyleSig_(master) {
  if (!master) return '';
  try {
    return JSON.stringify({ first: master.firstStyle || null, byId: master.byId || {} });
  } catch (ignored) {
    return '';
  }
}

function syncCopyStylesWithMaster_(copyId) {
  if (!copyId || copyId === MASTER_DOC_ID) return false;
  try {
    const master = getMasterStyleMap_();
    if (!master || (!master.firstStyle && !Object.keys(master.byId || {}).length)) return false;
    const mSig = masterStyleSig_(master);
    const key = 'synced_v3_' + copyId;
    const prev = getCachedJson_(key);
    // One cheap Drive call: skip the slow Docs reads if nothing changed since the last sync.
    const modified = getModifiedTime_(copyId);
    if (prev && modified && prev.modified === modified && prev.sig === mSig) return false;

    const copy = collectTabStyles_(fetchDocMetadata_(copyId));
    const requests = [];
    if (copy.isLegacy) {
      const req = buildStyleSyncRequest_(copy.firstStyle, master.firstStyle, null);
      if (req) requests.push(req);
    } else {
      // Always sync every tab, so later exports of other tabs can skip this work.
      Object.keys(copy.byId).forEach(function(tId) {
        const req = buildStyleSyncRequest_(copy.byId[tId], master.byId[tId] || master.firstStyle, tId);
        if (req) requests.push(req);
      });
    }

    if (requests.length) {
      Docs.Documents.batchUpdate({ requests: requests }, copyId);
      invalidateDocCache_(copyId);
    }
    putCachedJson_(key, { sig: mSig, modified: requests.length ? getModifiedTime_(copyId) : modified }, 21600);
    return requests.length > 0;
  } catch (err) {
    // Keep print and load resilient if master sync cannot run.
    console.warn('Style sync skipped: ' + safeMessage_(err));
    return false;
  }
}

function getModifiedTime_(fileId) {
  try {
    return Drive.Files.get(fileId, { fields: 'modifiedTime' }).modifiedTime || '';
  } catch (ignored) {
    return '';
  }
}

/** Export fetch that retries briefly when Google is rate limiting or has a transient error. */
function fetchExport_(url) {
  let response;
  for (let attempt = 0; attempt < 3; attempt++) {
    if (attempt) Utilities.sleep(1500 * attempt);
    response = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
      followRedirects: true
    });
    const code = response.getResponseCode();
    if (code !== 429 && code < 500) break;
  }
  return response;
}

function flattenTab_(tab, result, depth) {
  depth = depth || 0;
  const props = tab.tabProperties || {};
  const dt = tab.documentTab || {};
  const meta = extractStyleMeta_(dt.documentStyle);
  result.push({
    id: props.tabId || '',
    title: props.title || 'Untitled tab',
    parentTabId: props.parentTabId || null,
    depth: depth,
    orientation: meta.orientation,
    width: meta.width,
    height: meta.height,
    widthIn: meta.widthIn,
    heightIn: meta.heightIn,
    marginsIn: meta.marginsIn
  });
  (tab.childTabs || []).forEach(function(child) { flattenTab_(child, result, depth + 1); });
}

function dimToInches_(dim, fallbackIn) {
  if (!dim || dim.magnitude == null) return fallbackIn;
  const val = Number(dim.magnitude);
  if (!isFinite(val)) return fallbackIn;
  const unit = String(dim.unit || 'PT').toUpperCase();
  if (unit === 'PT') return Number((val / 72).toFixed(3));
  if (unit === 'IN') return Number(val.toFixed(3));
  if (unit === 'MM') return Number((val / 25.4).toFixed(3));
  if (unit === 'CM') return Number((val / 2.54).toFixed(3));
  return Number((val / 72).toFixed(3));
}

function extractStyleMeta_(style) {
  const s = style || {};
  const size = s.pageSize || null;
  // Default to A4 (8.27" x 11.69") and 0.5" margins when omitted; swap dimensions if flipPageOrientation is true.
  let widthIn = dimToInches_(size && size.width, 8.27);
  let heightIn = dimToInches_(size && size.height, 11.69);
  if (s.flipPageOrientation && heightIn > widthIn) {
    const tmp = widthIn;
    widthIn = heightIn;
    heightIn = tmp;
  }
  const orient = widthIn > heightIn ? 'L' : 'P';
  return {
    orientation: orient,
    width: size && size.width,
    height: size && size.height,
    widthIn: widthIn,
    heightIn: heightIn,
    marginsIn: {
      top: dimToInches_(s.marginTop, 0.5),
      bottom: dimToInches_(s.marginBottom, 0.5),
      left: dimToInches_(s.marginLeft, 0.5),
      right: dimToInches_(s.marginRight, 0.5)
    }
  };
}

function orientation_(size) {
  if (!size || !size.width || !size.height) return 'P';
  return Number(size.width.magnitude) > Number(size.height.magnitude) ? 'L' : 'P';
}

function renameCopy_(documentId, name) {
  const fileMeta = requireOwnedCopy_(documentId);
  const cleaned = String(name || '').replace(/[\u0000-\u001f\u007f]/g, '').trim();
  if (!cleaned) throw new Error('Enter a name for your copy.');
  if (cleaned.length > 180) throw new Error('Names must be 180 characters or fewer.');
  let updated = fileMeta;
  try {
    const res = Drive.Files.update({ name: cleaned }, fileMeta.id, null, { fields: 'id,name,webViewLink' });
    updated = { id: res.id, name: res.name, url: res.webViewLink || fileMeta.url };
  } catch (ignored) {
    const driveFile = DriveApp.getFileById(fileMeta.id);
    driveFile.setName(cleaned);
    updated = { id: driveFile.getId(), name: driveFile.getName(), url: driveFile.getUrl() };
  }
  touchRecent_(updated.id, updated);
  invalidateDocCache_(updated.id);
  return updated;
}

function replaceAll_(documentId, findText, replaceText, scope, tabId) {
  const file = requireOwnedCopy_(documentId);
  const needle = String(findText == null ? '' : findText);
  if (!needle) throw new Error('Enter text to find.');
  if (needle.length > 1000 || String(replaceText || '').length > 10000) throw new Error('Find or replace text is too long.');
  const request = { replaceAllText: { containsText: { text: needle, matchCase: true }, replaceText: String(replaceText == null ? '' : replaceText) } };
  if (scope === 'current' && tabId && tabId !== 'legacy') request.replaceAllText.tabsCriteria = { tabIds: [String(tabId)] };
  try {
    const response = Docs.Documents.batchUpdate({ requests: [request] }, file.id);
    invalidateDocCache_(file.id);
    touchRecent_(file.id);
    return { occurrencesChanged: (response.replies || []).reduce(function(total, reply) {
      return total + Number(reply.replaceAllText && reply.replaceAllText.occurrencesChanged || 0);
    }, 0) };
  } catch (err) {
    throw new Error('Find & Replace failed. ' + safeMessage_(err));
  }
}

function getTabText_(documentId, tabId) {
  const file = requireReadableDoc_(documentId);
  let doc;
  try {
    doc = Docs.Documents.get(file.id, { includeTabsContent: true, fields: TEXT_FIELDS_MASK });
  } catch (fieldsErr) {
    doc = Docs.Documents.get(file.id, { includeTabsContent: true });
  }
  let body = null;
  let title = file.name;
  if (tabId && tabId !== 'legacy' && doc.tabs && doc.tabs.length) {
    const found = findTabById_(doc.tabs, String(tabId));
    if (found) {
      body = found.documentTab && found.documentTab.body;
      title = (found.tabProperties && found.tabProperties.title) || title;
    }
  }
  if (!body) body = doc.body || (doc.tabs && doc.tabs[0] && doc.tabs[0].documentTab && doc.tabs[0].documentTab.body);
  return { tabId: tabId || 'legacy', title: title, text: extractBodyText_(body) };
}

function findTabById_(tabs, targetId) {
  for (let i = 0; i < tabs.length; i++) {
    const t = tabs[i];
    if (t.tabProperties && t.tabProperties.tabId === targetId) return t;
    if (t.childTabs && t.childTabs.length) {
      const child = findTabById_(t.childTabs, targetId);
      if (child) return child;
    }
  }
  return null;
}

function extractParagraphText_(paragraph) {
  if (!paragraph || !paragraph.elements) return '';
  let line = '';
  for (let i = 0; i < paragraph.elements.length; i++) {
    const el = paragraph.elements[i];
    if (el.textRun && el.textRun.content) line += el.textRun.content;
  }
  return line.replace(/\n+$/, '');
}

function extractBodyText_(body) {
  if (!body || !body.content) return '';
  const lines = [];
  for (let i = 0; i < body.content.length; i++) {
    const item = body.content[i];
    if (item.paragraph) {
      const txt = extractParagraphText_(item.paragraph);
      if (txt.trim()) lines.push(txt);
    } else if (item.table && item.table.tableRows) {
      const rows = item.table.tableRows;
      for (let r = 0; r < rows.length; r++) {
        const cells = rows[r].tableCells || [];
        const rowVals = [];
        for (let c = 0; c < cells.length; c++) {
          const cellParts = [];
          const cellContent = cells[c].content || [];
          for (let k = 0; k < cellContent.length; k++) {
            if (cellContent[k].paragraph) {
              const p = extractParagraphText_(cellContent[k].paragraph).trim();
              if (p) cellParts.push(p);
            }
          }
          rowVals.push(cellParts.join(' '));
        }
        const rowLine = rowVals.join('\t').trim();
        if (rowLine) lines.push(rowLine);
      }
    }
  }
  return lines.join('\n');
}

function appendToTab_(documentId, tabId, text) {
  const file = requireOwnedCopy_(documentId);
  const raw = String(text == null ? '' : text).replace(/\r\n/g, '\n');
  if (!raw.trim()) throw new Error('Enter or paste text first.');
  if (raw.length > 20000) throw new Error('Pasted text must be 20,000 characters or fewer.');
  const loc = tabId && tabId !== 'legacy' ? { tabId: String(tabId) } : {};
  try {
    Docs.Documents.batchUpdate({
      requests: [{ insertText: { text: '\n' + raw, endOfSegmentLocation: loc } }]
    }, file.id);
    invalidateDocCache_(file.id);
    touchRecent_(file.id);
    return { appendedLength: raw.length };
  } catch (err) {
    throw new Error('Could not paste into document. ' + safeMessage_(err));
  }
}

function exportPdf_(documentId, tabId) {
  const started = Date.now();
  const file = requireReadableDoc_(documentId);
  if (!file.isMaster) syncCopyStylesWithMaster_(file.id);
  const synced = Date.now();
  const tabQuery = tabId && tabId !== 'all' && tabId !== 'legacy' ? '&tab=' + encodeURIComponent(tabId) : '';
  const url = 'https://docs.google.com/document/d/' + encodeURIComponent(file.id) + '/export?format=pdf' + tabQuery;
  try {
    const response = fetchExport_(url);
    console.log('exportPdf tab=' + tabId + ' prepareMs=' + (synced - started) + ' exportMs=' + (Date.now() - synced));
    const code = response.getResponseCode();
    if (code < 200 || code >= 300) throw new Error('Google export returned HTTP ' + code + '.');
    const blob = response.getBlob();
    if (blob.getContentType().indexOf('pdf') === -1) throw new Error('Google did not return a PDF.');
    return { fileName: file.name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf', mimeType: 'application/pdf', base64: Utilities.base64Encode(blob.getBytes()) };
  } catch (err) {
    throw new Error('Could not export this copy as PDF. ' + safeMessage_(err));
  }
}

function exportPdfBatch_(documentId, tabIds) {
  const file = requireReadableDoc_(documentId);
  const ids = Array.isArray(tabIds) ? tabIds : [];
  if (!ids.length) return [];
  if (!file.isMaster) syncCopyStylesWithMaster_(file.id, ids);
  const token = ScriptApp.getOAuthToken();
  const baseName = file.name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf';
  const requests = ids.map(function(tabId) {
    const tabQuery = tabId && tabId !== 'all' && tabId !== 'legacy' ? '&tab=' + encodeURIComponent(tabId) : '';
    return {
      url: 'https://docs.google.com/document/d/' + encodeURIComponent(file.id) + '/export?format=pdf' + tabQuery,
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true,
      followRedirects: true
    };
  });
  try {
    const responses = UrlFetchApp.fetchAll(requests);
    return responses.map(function(response, idx) {
      const code = response.getResponseCode();
      if (code < 200 || code >= 300) throw new Error('Google export returned HTTP ' + code + '.');
      const blob = response.getBlob();
      if (blob.getContentType().indexOf('pdf') === -1) throw new Error('Google did not return a PDF.');
      return {
        tabId: ids[idx],
        fileName: baseName,
        mimeType: 'application/pdf',
        base64: Utilities.base64Encode(blob.getBytes())
      };
    });
  } catch (err) {
    throw new Error('Could not batch export PDFs. ' + safeMessage_(err));
  }
}

function exportHtml_(documentId, tabId) {
  const file = requireReadableDoc_(documentId);
  if (!file.isMaster) syncCopyStylesWithMaster_(file.id, tabId ? [tabId] : null);
  const masterMeta = getMasterTabStyleMeta_(tabId);
  const tabQuery = tabId && tabId !== 'all' && tabId !== 'legacy' ? '&tab=' + encodeURIComponent(tabId) : '';
  const url = 'https://docs.google.com/document/d/' + encodeURIComponent(file.id) + '/export?format=html' + tabQuery;
  try {
    const response = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
      followRedirects: true
    });
    const code = response.getResponseCode();
    if (code < 200 || code >= 300) throw new Error('Google export returned HTTP ' + code + '.');
    return { html: response.getContentText('UTF-8'), style: masterMeta };
  } catch (err) {
    throw new Error('Could not export printable HTML. ' + safeMessage_(err));
  }
}

function exportHtmlBatch_(documentId, tabIds) {
  const file = requireReadableDoc_(documentId);
  const ids = Array.isArray(tabIds) ? tabIds : [];
  if (!ids.length) return [];
  if (!file.isMaster) syncCopyStylesWithMaster_(file.id, ids);
  const token = ScriptApp.getOAuthToken();
  const requests = ids.map(function(tabId) {
    const tabQuery = tabId && tabId !== 'all' && tabId !== 'legacy' ? '&tab=' + encodeURIComponent(tabId) : '';
    return {
      url: 'https://docs.google.com/document/d/' + encodeURIComponent(file.id) + '/export?format=html' + tabQuery,
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true,
      followRedirects: true
    };
  });
  try {
    const responses = UrlFetchApp.fetchAll(requests);
    return responses.map(function(response, idx) {
      const code = response.getResponseCode();
      if (code < 200 || code >= 300) throw new Error('Google export returned HTTP ' + code + '.');
      return { tabId: ids[idx], html: response.getContentText('UTF-8'), style: getMasterTabStyleMeta_(ids[idx]) };
    });
  } catch (err) {
    throw new Error('Could not batch export printable HTML. ' + safeMessage_(err));
  }
}

function checkOwnedDoc_(id, cachedEmail) {
  if (!id || id === MASTER_DOC_ID) return null;
  try {
    const email = cachedEmail != null ? cachedEmail : (Session.getEffectiveUser().getEmail() || '').toLowerCase();
    try {
      const meta = Drive.Files.get(id, { fields: 'id,name,webViewLink,trashed,mimeType,owners(emailAddress,me),appProperties' });
      if (!meta || meta.trashed || meta.mimeType !== GOOGLE_DOC_MIME) return null;
      const owners = meta.owners || [];
      if (owners.length) {
        const owned = owners.some(function(o) {
          return o.me || (email && o.emailAddress && o.emailAddress.toLowerCase() === email);
        });
        if (!owned) return null;
      }
      return {
        id: meta.id,
        name: meta.name,
        url: meta.webViewLink || ('https://docs.google.com/document/d/' + encodeURIComponent(meta.id) + '/edit'),
        sourceId: (meta.appProperties && meta.appProperties.sourceId) || '',
        isCopyTag: Boolean(meta.appProperties && meta.appProperties.exactPrintCopy === '1')
      };
    } catch (driveErr) {
      const file = DriveApp.getFileById(id);
      if (file.isTrashed() || file.getMimeType() !== MimeType.GOOGLE_DOCS) return null;
      const owner = file.getOwner();
      if (owner && email && owner.getEmail().toLowerCase() !== email) return null;
      return { id: file.getId(), name: file.getName(), url: file.getUrl(), sourceId: '', isCopyTag: false };
    }
  } catch (ignored) {
    return null;
  }
}

function removeRecent_(id) {
  invalidateDocCache_(id);
  const list = readRecentProperty_().filter(function(x) { return x.id !== id; });
  writeRecentProperty_(list);
}

function requireReadableDoc_(documentId) {
  const id = String(documentId || '');
  if (!id) throw new Error('No document selected.');
  if (id === MASTER_DOC_ID) {
    const cachedMaster = getCachedJson_('readable_master_' + id);
    if (cachedMaster && cachedMaster.id === id) return cachedMaster;
    const activeEmail = (Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').trim();
    try {
      const meta = Drive.Files.get(id, { fields: 'id,name,webViewLink,trashed,mimeType', supportsAllDrives: true });
      if (!meta || meta.trashed || meta.mimeType !== GOOGLE_DOC_MIME) {
        throw new Error('The Master Google Doc is not available.');
      }
      const res = {
        id: meta.id,
        name: meta.name || 'Master Document',
        url: meta.webViewLink || ('https://docs.google.com/document/d/' + encodeURIComponent(meta.id) + '/preview'),
        isMaster: true
      };
      putCachedJson_('readable_master_' + id, res, 120);
      return res;
    } catch (driveErr) {
      try {
        const file = DriveApp.getFileById(id);
        if (file.isTrashed() || file.getMimeType() !== MimeType.GOOGLE_DOCS) {
          throw new Error('The Master Google Doc is not available.');
        }
        const fallback = { id: file.getId(), name: file.getName(), url: file.getUrl(), isMaster: true };
        putCachedJson_('readable_master_' + id, fallback, 120);
        return fallback;
      } catch (err) {
        const msg = safeMessage_(err || driveErr);
        if (/not found|insufficient|permission|forbidden|unauthorized|403|404/i.test(msg)) {
          const acct = activeEmail ? ' (' + activeEmail + ')' : '';
          throw new Error('Access denied: You need Viewer permission on the Master Google Doc' + acct + '. Ask the owner to share the Master Doc with you.');
        }
        throw new Error('Could not open the Master Google Doc. ' + msg);
      }
    }
  }
  const owned = requireOwnedCopy_(id);
  owned.isMaster = false;
  return owned;
}

function requireOwnedCopy_(documentId) {
  const id = String(documentId || '');
  if (!id || id === MASTER_DOC_ID) throw new Error('The master document is locked. Select one of your personal copies.');
  const cached = getCachedJson_('owned_' + id);
  if (cached && cached.id === id) return cached;

  const recents = readRecentProperty_();
  const inRecents = recents.some(function(item) { return item.id === id; });
  const email = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  try {
    const meta = Drive.Files.get(id, { fields: 'id,name,webViewLink,trashed,mimeType,owners(emailAddress,me),appProperties' });
    if (!meta || meta.trashed || meta.mimeType !== GOOGLE_DOC_MIME) {
      removeRecent_(id);
      throw new Error('This copy was deleted or is not a Google Doc.');
    }
    const owners = meta.owners || [];
    if (owners.length) {
      const owned = owners.some(function(o) {
        return o.me || (email && o.emailAddress && o.emailAddress.toLowerCase() === email);
      });
      if (!owned) throw new Error('Only the owner can edit this personal copy.');
    }
    const hasTag = Boolean(meta.appProperties && meta.appProperties.exactPrintCopy === '1');
    if (!inRecents && !hasTag) {
      throw new Error('This document is not registered as one of your personal copies.');
    }
    const result = {
      id: meta.id,
      name: meta.name,
      url: meta.webViewLink || ('https://docs.google.com/document/d/' + encodeURIComponent(meta.id) + '/edit')
    };
    putCachedJson_('owned_' + id, result, 300);
    return result;
  } catch (driveErr) {
    if (driveErr && /deleted or is not|Only the owner|not registered/.test(String(driveErr.message || ''))) throw driveErr;
    if (!inRecents) throw new Error('This document is not registered as one of your personal copies.');
    let file;
    try { file = DriveApp.getFileById(id); } catch (err) { removeRecent_(id); throw new Error('This copy is no longer available in your Drive.'); }
    if (file.isTrashed() || file.getMimeType() !== MimeType.GOOGLE_DOCS) { removeRecent_(id); throw new Error('This copy was deleted or is not a Google Doc.'); }
    const owner = file.getOwner();
    if (owner && email && owner.getEmail().toLowerCase() !== email) throw new Error('Only the owner can edit this personal copy.');
    const fallbackResult = { id: file.getId(), name: file.getName(), url: file.getUrl() };
    putCachedJson_('owned_' + id, fallbackResult, 300);
    return fallbackResult;
  }
}

function getRecentDocs_(clientRecentIds) {
  const email = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (clientRecentIds !== undefined && clientRecentIds !== null) {
    return buildVisitorRecents_(clientRecentIds, null, email, MASTER_DOC_ID);
  }
  const stored = readRecentProperty_();
  if (!stored.length) return [];

  const valid = [];
  let byId = null;
  let hasMore = false;
  try {
    const res = Drive.Files.list({
      q: "mimeType='application/vnd.google-apps.document' and trashed=false and 'me' in owners",
      fields: 'nextPageToken,files(id,name,webViewLink)',
      orderBy: 'viewedByMeTime desc',
      pageSize: 100
    });
    byId = {};
    (res.files || []).forEach(function(f) { byId[f.id] = f; });
    hasMore = Boolean(res.nextPageToken);
  } catch (ignored) {
    byId = null;
  }

  stored.forEach(function(item) {
    if (byId && byId[item.id]) {
      const f = byId[item.id];
      valid.push({
        id: f.id,
        name: f.name,
        url: f.webViewLink || ('https://docs.google.com/document/d/' + encodeURIComponent(f.id) + '/edit'),
        sourceId: item.sourceId || '',
        lastOpened: item.lastOpened || ''
      });
    } else if (!byId || hasMore) {
      const file = checkOwnedDoc_(item.id, email);
      if (file) {
        valid.push({ id: file.id, name: file.name, url: file.url, sourceId: item.sourceId || '', lastOpened: item.lastOpened || '' });
      }
    }
  });
  valid.sort(function(a, b) { return String(b.lastOpened).localeCompare(String(a.lastOpened)); });
  writeRecentProperty_(valid);
  return valid;
}

function readRecentProperty_() {
  try { return JSON.parse(PropertiesService.getUserProperties().getProperty(RECENTS_KEY) || '[]').filter(function(x) { return x && x.id; }); }
  catch (ignored) { return []; }
}
function addRecent_(entry) {
  const list = readRecentProperty_().filter(function(x) { return x.id !== entry.id; });
  list.unshift(entry);
  writeRecentProperty_(list.slice(0, MAX_RECENTS));
}
function touchRecent_(id, file) {
  const list = readRecentProperty_();
  const idx = list.findIndex(function(x) { return x.id === id; });
  if (idx === -1) return;
  const item = list.splice(idx, 1)[0];
  item.lastOpened = new Date().toISOString();
  if (file) {
    item.name = file.name || (typeof file.getName === 'function' ? file.getName() : item.name);
    item.url = file.url || (typeof file.getUrl === 'function' ? file.getUrl() : item.url);
  }
  list.unshift(item);
  writeRecentProperty_(list.slice(0, MAX_RECENTS));
}
function writeRecentProperty_(list) { PropertiesService.getUserProperties().setProperty(RECENTS_KEY, JSON.stringify(list.slice(0, MAX_RECENTS))); }
function assertConfigured_() { if (!MASTER_DOC_ID || MASTER_DOC_ID === 'YOUR_MASTER_DOC_ID') throw new Error('Set MASTER_DOC_ID in Code.gs before deploying.'); }
function safeMessage_(err) { return String(err && err.message ? err.message : err || 'Unexpected error').slice(0, 700); }
function jsonOutput_(value) { return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }

/**
 * Owner-only manual helper (run from Apps Script editor) to move cluttered
 * "SSC ALL DOCS - ..." / exactPrintCopy duplicates from your Drive to Trash.
 */
function cleanupMasterCopiesFromMyDrive() {
  let trashedCount = 0;
  let pageToken = null;
  do {
    const res = Drive.Files.list({
      q: "mimeType='application/vnd.google-apps.document' and trashed=false and 'me' in owners and (name contains 'SSC ALL DOCS - ' or appProperties has { key='exactPrintCopy' and value='1' })",
      fields: 'nextPageToken,files(id,name)',
      pageSize: 100,
      pageToken: pageToken || undefined
    });
    const files = res.files || [];
    for (let i = 0; i < files.length; i++) {
      if (files[i].id === MASTER_DOC_ID) continue;
      try {
        Drive.Files.update({ trashed: true }, files[i].id);
        trashedCount++;
      } catch (ignored) {}
    }
    pageToken = res.nextPageToken || null;
  } while (pageToken);
  writeRecentProperty_([]);
  Logger.log('Moved ' + trashedCount + ' duplicate copies to Trash.');
  return trashedCount;
}