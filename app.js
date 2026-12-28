/* ==========================================================================
   RadTemplate — Heading-Only Radiology Template Finder
   STRICT DESIGN GUARANTEE:
   - Never fetches, indexes, or searches report body content.
   - Standard (non-#) templates load by default from data/standard-index.json.
   - Segregated # templates load lazily from data/hash-index.json only when requested.
   ========================================================================== */

(() => {
  'use strict';

  const STORAGE = {
    theme: 'radtpl_theme_v1',
    pinned: 'radtpl_pinned_v1',
    recent: 'radtpl_recent_v1',
    engine: 'radtpl_viewer_engine_v1',
  };

  const MOD_ORDER = ['CT', 'MRI', 'US', 'DX', 'MG', 'NM', 'PT'];
  const MOD_LABELS = {
    CT: 'CT',
    MRI: 'MRI',
    US: 'US / USG',
    DX: 'X-Ray',
    MG: 'Mammo',
    NM: 'NM',
    PT: 'PET-CT',
  };

  const state = {
    meta: null,
    standard: [],
    hash: [],
    hashLoaded: false,
    hashLoadingPromise: null,

    activeGroup: 'standard', // 'standard' | 'hash' | 'pinned'
    activeModality: 'ALL',
    query: '',
    filtered: [],
    selectedId: null,
    selectedItem: null,
    viewerEngine: loadStorage(STORAGE.engine, 'office'), // 'office' | 'google'

    pinnedIds: new Set(loadStorage(STORAGE.pinned, [])),
    recentEntries: loadStorage(STORAGE.recent, []), // [{id, group, name, modality}]
  };

  // Cache DOM refs
  const el = {
    shell: document.querySelector('.app-shell'),
    tabStandard: document.getElementById('tab-standard'),
    tabHash: document.getElementById('tab-hash'),
    tabPinned: document.getElementById('tab-pinned'),
    countStandard: document.getElementById('count-standard'),
    countHash: document.getElementById('count-hash'),
    countPinned: document.getElementById('count-pinned'),
    themeToggle: document.getElementById('theme-toggle'),

    searchBox: document.querySelector('.search-box'),
    searchInput: document.getElementById('search-input'),
    searchClear: document.getElementById('search-clear'),
    modalityFilters: document.getElementById('modality-filters'),
    resultsSummary: document.getElementById('results-summary'),
    resultsScroll: document.getElementById('results-scroll'),
    templateList: document.getElementById('template-list'),
    emptyState: document.getElementById('empty-state'),
    emptyTitle: document.getElementById('empty-title'),
    emptyDesc: document.getElementById('empty-desc'),
    emptyResetBtn: document.getElementById('empty-reset-btn'),
    emptySwitchBtn: document.getElementById('empty-switch-btn'),

    viewerWelcome: document.getElementById('viewer-welcome'),
    viewerActive: document.getElementById('viewer-active'),
    recentBlock: document.getElementById('recent-block'),
    recentList: document.getElementById('recent-list'),

    mobileBackBtn: document.getElementById('mobile-back-btn'),
    viewerModBadge: document.getElementById('viewer-modality-badge'),
    viewerGroupBadge: document.getElementById('viewer-group-badge'),
    viewerSize: document.getElementById('viewer-size'),
    viewerTitle: document.getElementById('viewer-title'),
    viewerAltTitle: document.getElementById('viewer-alt-title'),

    engineOffice: document.getElementById('engine-office'),
    engineGoogle: document.getElementById('engine-google'),
    reloadViewerBtn: document.getElementById('reload-viewer-btn'),
    pinActiveBtn: document.getElementById('pin-active-btn'),
    pinActiveLabel: document.getElementById('pin-active-label'),
    copyHeadingBtn: document.getElementById('copy-heading-btn'),
    openWordTab: document.getElementById('open-word-tab'),
    downloadDocxBtn: document.getElementById('download-docx-btn'),

    viewerLoading: document.getElementById('viewer-loading'),
    viewerLocalNotice: document.getElementById('viewer-localhost-notice'),
    noticeDownloadBtn: document.getElementById('notice-download-btn'),
    noticeCopyUrlBtn: document.getElementById('notice-copy-url-btn'),
    docIframe: document.getElementById('doc-iframe'),
    viewerFilePath: document.getElementById('viewer-file-path'),
    copyLinkBtn: document.getElementById('copy-link-btn'),
    toast: document.getElementById('toast'),
  };

  let toastTimer = null;
  let loadFallbackTimer = null;

  /* ------------------------------------------------------------------------
     Storage & Theme Helpers
     ------------------------------------------------------------------------ */

  function loadStorage(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  }

  function saveStorage(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value));
    } catch {
      /* ignore quota errors */
    }
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    saveStorage(STORAGE.theme, theme);
  }

  function initTheme() {
    const saved = loadStorage(STORAGE.theme, null);
    if (saved === 'dark' || saved === 'light') {
      applyTheme(saved);
    } else {
      applyTheme('light');
    }
  }

  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.toast.classList.remove('is-visible');
    }, 2000);
  }

  /* ------------------------------------------------------------------------
     Data Loading (Heading Metadata ONLY, Lazy # Archive)
     ------------------------------------------------------------------------ */

  async function initData() {
    try {
      const [metaRes, stdRes] = await Promise.all([
        fetch('data/meta.json'),
        fetch('data/standard-index.json'),
      ]);
      if (!metaRes.ok || !stdRes.ok) {
        throw new Error('Failed to load template heading index');
      }
      state.meta = await metaRes.json();
      state.standard = await stdRes.json();

      el.countStandard.textContent = state.meta.groups.standard.count;
      el.countHash.textContent = state.meta.groups.hash.count;
      updatePinnedCount();

      renderModalityFilters();
      applyFiltersAndRender();
      renderRecent();
    } catch (err) {
      el.resultsSummary.textContent = 'Could not load template index';
      el.emptyState.classList.remove('hidden');
      el.emptyTitle.textContent = 'Index failed to load';
      el.emptyDesc.textContent = err.message || 'Please reload the page.';
    }
  }

  async function ensureHashLoaded() {
    if (state.hashLoaded) return state.hash;
    if (state.hashLoadingPromise) return state.hashLoadingPromise;

    el.resultsSummary.textContent = 'Loading # template headings…';
    state.hashLoadingPromise = fetch('data/hash-index.json')
      .then((res) => {
        if (!res.ok) throw new Error('Failed to load # templates index');
        return res.json();
      })
      .then((items) => {
        state.hash = items;
        state.hashLoaded = true;
        updatePinnedCount();
        renderRecent();
        return items;
      })
      .catch((err) => {
        state.hashLoadingPromise = null;
        showToast('Could not load # templates');
        throw err;
      });
    return state.hashLoadingPromise;
  }

  function getActivePoolItems() {
    if (state.activeGroup === 'standard') return state.standard;
    if (state.activeGroup === 'hash') return state.hash;
    // Pinned: combine standard + loaded hash (if user pinned any hash items, auto-load hash on demand)
    const combined = state.hashLoaded ? [...state.standard, ...state.hash] : [...state.standard];
    return combined.filter((it) => state.pinnedIds.has(it.id));
  }

  /* ------------------------------------------------------------------------
     Normalization & Heading-Only Search Engine
     ------------------------------------------------------------------------ */

  function normalizeForSearch(str) {
    return String(str || '')
      .toLowerCase()
      .replace(/c\.?\s*t\.?/g, 'ct')
      .replace(/m\.?\s*r\.?\s*i\.?/g, 'mri')
      .replace(/u\.?\s*s\.?\s*g?\.?/g, 'usg')
      .replace(/[^a-z0-9]+/g, ' ')
      .trim();
  }

  function expandTokenVariants(token) {
    const t = token.toLowerCase();
    const variants = new Set([t]);
    if (t === 'us' || t === 'usg' || t === 'ultrasound') {
      variants.add('us');
      variants.add('usg');
      variants.add('ultrasound');
    }
    if (t === 'xray' || t === 'dx' || t === 'radiograph') {
      variants.add('x');
      variants.add('ray');
      variants.add('dx');
    }
    if (t === 'ls' || t === 'lumbosacral') {
      variants.add('ls');
      variants.add('lumbosacral');
    }
    if (t === 'dorsolumbar' || t === 'dl') {
      variants.add('dl');
      variants.add('dorsolumbar');
    }
    if (t === 'mammo' || t === 'mammogram' || t === 'mg') {
      variants.add('mammo');
      variants.add('mammogram');
      variants.add('mg');
    }
    if (t === 'angio' || t === 'angiography' || t === 'angiogram') {
      variants.add('angio');
      variants.add('angiography');
      variants.add('angiogram');
    }
    if (t === 'plain' || t === 'ncct') {
      variants.add('plain');
      variants.add('ncct');
    }
    return [...variants];
  }

  function scoreHeadingMatch(item, queryRaw) {
    if (!queryRaw) return 1;
    const normQuery = normalizeForSearch(queryRaw);
    if (!normQuery) return 1;

    const rawTokens = normQuery.split(/\s+/).filter(Boolean);
    const nameNorm = normalizeForSearch(item.name);
    const altNorm = normalizeForSearch(item.altTitle);
    const modNorm = item.modality.toLowerCase();
    const combinedNorm = `${nameNorm} ${altNorm} ${modNorm}`;

    // Every query token (or its radiology synonym) must match HEADING metadata only
    for (const tok of rawTokens) {
      const variants = expandTokenVariants(tok);
      const matched = variants.some((v) => combinedNorm.includes(v));
      if (!matched) return 0;
    }

    let score = 10;
    if (nameNorm.includes(normQuery)) score += 30;
    if (nameNorm.replace(/^#\s*/, '').startsWith(normQuery)) score += 25;
    if (rawTokens.every((tok) => expandTokenVariants(tok).some((v) => nameNorm.includes(v)))) {
      score += 18;
    }
    // Prefer shorter, cleaner exact headings
    score -= Math.min(nameNorm.length * 0.05, 5);
    return score;
  }

  function escapeHtml(text) {
    return String(text || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function highlightHeading(text, queryRaw) {
    const safe = escapeHtml(text);
    const terms = String(queryRaw || '')
      .trim()
      .split(/\s+/)
      .map((t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
      .filter((t) => t.length >= 2);
    if (!terms.length) return safe;

    // Also highlight C.T. when user searches CT
    const patternParts = terms.map((t) => {
      if (t.toLowerCase() === 'ct') return 'c\\.?\\s*t\\.?';
      return t;
    });
    const regex = new RegExp(`(${patternParts.join('|')})`, 'gi');
    return safe.replace(regex, '<mark>$1</mark>');
  }

  function formatBytes(bytes) {
    if (!bytes) return '';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  }

  /* ------------------------------------------------------------------------
     Filtering & Rendering
     ------------------------------------------------------------------------ */

  function renderModalityFilters() {
    const pool = getActivePoolItems();
    const counts = {};
    for (const item of pool) {
      counts[item.modality] = (counts[item.modality] || 0) + 1;
    }

    const availableMods = MOD_ORDER.filter((m) => counts[m]);
    if (state.activeModality !== 'ALL' && !counts[state.activeModality]) {
      state.activeModality = 'ALL';
    }

    const frag = document.createDocumentFragment();
    const makeChip = (mod, label, count) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `mod-chip${state.activeModality === mod ? ' is-active' : ''}`;
      btn.dataset.mod = mod;
      btn.setAttribute('aria-pressed', String(state.activeModality === mod));
      btn.innerHTML = `<span>${escapeHtml(label)}</span><span class="mod-chip-count">${count}</span>`;
      btn.addEventListener('click', () => {
        state.activeModality = mod;
        renderModalityFilters();
        applyFiltersAndRender();
      });
      return btn;
    };

    frag.appendChild(makeChip('ALL', 'All', pool.length));
    for (const m of availableMods) {
      frag.appendChild(makeChip(m, MOD_LABELS[m] || m, counts[m]));
    }

    el.modalityFilters.innerHTML = '';
    el.modalityFilters.appendChild(frag);
  }

  function applyFiltersAndRender() {
    const pool = getActivePoolItems();
    const q = state.query.trim();

    const matched = [];
    for (const item of pool) {
      if (state.activeModality !== 'ALL' && item.modality !== state.activeModality) continue;
      const score = scoreHeadingMatch(item, q);
      if (score > 0) {
        matched.push({ item, score });
      }
    }

    if (q) {
      matched.sort((a, b) => {
        if (b.score !== a.score) return b.score - a.score;
        return a.item.name.localeCompare(b.item.name);
      });
    }

    state.filtered = matched.map((m) => m.item);
    renderTemplateList();
  }

  function renderTemplateList() {
    const q = state.query.trim();
    const poolLabel =
      state.activeGroup === 'standard'
        ? 'standard'
        : state.activeGroup === 'hash'
        ? '# archive'
        : 'pinned';

    const modText = state.activeModality === 'ALL' ? '' : ` · ${state.activeModality}`;
    el.resultsSummary.textContent = `${state.filtered.length} ${state.filtered.length === 1 ? 'template' : 'templates'} in ${poolLabel}${modText}`;

    el.templateList.innerHTML = '';

    if (state.filtered.length === 0) {
      el.emptyState.classList.remove('hidden');
      if (state.activeGroup === 'pinned' && state.pinnedIds.size === 0) {
        el.emptyTitle.textContent = 'No pinned templates yet';
        el.emptyDesc.textContent = 'Star your daily CT / MRI templates for instant 1-click access.';
        el.emptyResetBtn.textContent = 'Go to Standard';
        el.emptySwitchBtn.classList.add('hidden');
      } else {
        el.emptyTitle.textContent = 'No matching headings';
        el.emptyDesc.textContent = q
          ? `No headings in ${poolLabel} matched "${q}".`
          : 'No templates match this modality filter.';
        el.emptyResetBtn.textContent = 'Reset filters';

        if (state.activeGroup === 'standard' && q) {
          el.emptySwitchBtn.textContent = 'Search # Templates (228) →';
          el.emptySwitchBtn.classList.remove('hidden');
        } else if (state.activeGroup === 'hash' && q) {
          el.emptySwitchBtn.textContent = 'Search Standard (72) →';
          el.emptySwitchBtn.classList.remove('hidden');
        } else {
          el.emptySwitchBtn.classList.add('hidden');
        }
      }
      return;
    }

    el.emptyState.classList.add('hidden');

    const frag = document.createDocumentFragment();
    for (const item of state.filtered) {
      const li = document.createElement('li');
      const isSelected = item.id === state.selectedId;
      const isPinned = state.pinnedIds.has(item.id);
      li.className = `tpl-item${isSelected ? ' is-selected' : ''}`;
      li.dataset.id = item.id;
      li.setAttribute('role', 'option');
      li.setAttribute('aria-selected', String(isSelected));

      const altHtml = item.altTitle
        ? `<div class="tpl-alt" title="${escapeHtml(item.altTitle)}">${highlightHeading(item.altTitle, q)}</div>`
        : '';

      const hashTagHtml = item.isHash ? `<span class="hash-pill-inline"># template</span>` : '';

      li.innerHTML = `
        <span class="mod-badge mod-${escapeHtml(item.modality)}">${escapeHtml(item.modality)}</span>
        <div class="tpl-body">
          <div class="tpl-name">${highlightHeading(item.name, q)}</div>
          ${altHtml}
          <div class="tpl-meta-line">
            ${hashTagHtml}
            <span>${formatBytes(item.sizeBytes)}</span>
          </div>
        </div>
        <div class="tpl-actions">
          <button type="button" class="row-action${isPinned ? ' is-pinned' : ''}" data-action="pin" title="${isPinned ? 'Unpin' : 'Pin template'}" aria-label="${isPinned ? 'Unpin' : 'Pin'} ${escapeHtml(item.name)}">
            <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
              <polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"></polygon>
            </svg>
          </button>
          <a class="row-action" data-action="download" href="${escapeHtml(item.file)}" download title="Download .docx" aria-label="Download ${escapeHtml(item.name)}">
            <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round">
              <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
              <polyline points="7 10 12 15 17 10"></polyline>
              <line x1="12" y1="15" x2="12" y2="3"></line>
            </svg>
          </a>
        </div>
      `;

      li.addEventListener('click', (e) => {
        const actionEl = e.target.closest('[data-action]');
        if (actionEl) {
          e.stopPropagation();
          if (actionEl.dataset.action === 'pin') {
            togglePin(item.id);
          }
          return;
        }
        selectTemplate(item);
      });

      frag.appendChild(li);
    }

    el.templateList.appendChild(frag);
  }

  /* ------------------------------------------------------------------------
     Group Switching
     ------------------------------------------------------------------------ */

  async function switchGroup(group, keepQuery = true) {
    state.activeGroup = group;

    [el.tabStandard, el.tabHash, el.tabPinned].forEach((btn) => {
      const active = btn.dataset.group === group;
      btn.classList.toggle('is-active', active);
      btn.setAttribute('aria-pressed', String(active));
    });

    if (!keepQuery) {
      state.query = '';
      el.searchInput.value = '';
      el.searchBox.classList.remove('has-value');
      el.searchClear.classList.add('hidden');
    }

    if (group === 'hash' || (group === 'pinned' && state.pinnedIds.size > 0 && !state.hashLoaded)) {
      try {
        await ensureHashLoaded();
      } catch {
        if (group === 'hash') {
          state.activeModality = 'ALL';
          el.modalityFilters.innerHTML = '';
          el.templateList.innerHTML = '';
          el.resultsSummary.textContent = 'Could not load # templates';
          el.emptyState.classList.remove('hidden');
          el.emptyTitle.textContent = 'Could not load # templates';
          el.emptyDesc.textContent = 'Check your connection and try switching tabs again.';
          el.emptyResetBtn.textContent = 'Back to Standard';
          el.emptySwitchBtn.classList.add('hidden');
          return;
        }
        // For Pinned, fall through and still display any pinned Standard templates
      }
    }

    state.activeModality = 'ALL';
    renderModalityFilters();
    applyFiltersAndRender();
    el.resultsScroll.scrollTop = 0;
  }

  /* ------------------------------------------------------------------------
     Document Viewer (MS Word Online + Google Docs fallback)
     ------------------------------------------------------------------------ */

  function isLocalHost() {
    const h = location.hostname;
    return (
      !h ||
      h === 'localhost' ||
      h === '127.0.0.1' ||
      h === '::1' ||
      location.protocol === 'file:'
    );
  }

  function getAbsoluteDocUrl(item) {
    return new URL(item.file, location.href).href;
  }

  function getViewerUrl(item, engine, mode = 'embed') {
    const absUrl = encodeURIComponent(getAbsoluteDocUrl(item));
    if (engine === 'google') {
      return mode === 'tab'
        ? `https://docs.google.com/viewer?url=${absUrl}`
        : `https://docs.google.com/gview?url=${absUrl}&embedded=true`;
    }
    // Microsoft Office Online Word Viewer
    return mode === 'tab'
      ? `https://view.officeapps.live.com/op/view.aspx?src=${absUrl}`
      : `https://view.officeapps.live.com/op/embed.aspx?src=${absUrl}`;
  }

  function selectTemplate(item) {
    state.selectedId = item.id;
    state.selectedItem = item;

    // Highlight selected row without full rerender
    el.templateList.querySelectorAll('.tpl-item').forEach((node) => {
      const sel = node.dataset.id === item.id;
      node.classList.toggle('is-selected', sel);
      node.setAttribute('aria-selected', String(sel));
    });

    // Update header metadata
    el.viewerWelcome.classList.add('hidden');
    el.viewerActive.classList.remove('hidden');
    el.shell.classList.add('mobile-viewer-open');

    el.viewerModBadge.textContent = item.modality;
    el.viewerModBadge.className = `mod-badge mod-${item.modality}`;
    el.viewerGroupBadge.textContent = item.isHash ? '# Template' : 'Standard';
    el.viewerGroupBadge.className = `pool-badge${item.isHash ? ' is-hash' : ''}`;
    el.viewerSize.textContent = formatBytes(item.sizeBytes);
    el.viewerTitle.textContent = item.name;

    if (item.altTitle) {
      el.viewerAltTitle.textContent = item.altTitle;
      el.viewerAltTitle.classList.remove('hidden');
    } else {
      el.viewerAltTitle.classList.add('hidden');
    }

    el.downloadDocxBtn.href = item.file;
    el.noticeDownloadBtn.href = item.file;
    el.openWordTab.href = getViewerUrl(item, state.viewerEngine, 'tab');
    el.viewerFilePath.textContent = item.file;

    updateActivePinButton();
    syncEngineButtons();
    loadIframe(item);
    recordRecent(item);
  }

  function syncEngineButtons() {
    el.engineOffice.classList.toggle('is-active', state.viewerEngine === 'office');
    el.engineGoogle.classList.toggle('is-active', state.viewerEngine === 'google');
    if (state.selectedItem) {
      el.openWordTab.href = getViewerUrl(state.selectedItem, state.viewerEngine, 'tab');
      el.openWordTab.querySelector('span').textContent =
        state.viewerEngine === 'google' ? 'Open in Viewer' : 'Open in Word';
    }
  }

  function loadIframe(item, cacheBust = false) {
    clearTimeout(loadFallbackTimer);

    if (isLocalHost()) {
      el.viewerLoading.classList.add('hidden');
      el.docIframe.src = 'about:blank';
      el.viewerLocalNotice.classList.remove('hidden');
      return;
    }

    el.viewerLocalNotice.classList.add('hidden');
    el.viewerLoading.classList.remove('hidden');

    let url = getViewerUrl(item, state.viewerEngine, 'embed');
    if (cacheBust) url += `&_t=${Date.now()}`;
    el.docIframe.src = url;

    // Never keep spinner stuck if viewer suppresses load event
    loadFallbackTimer = setTimeout(() => {
      el.viewerLoading.classList.add('hidden');
    }, 5500);
  }

  /* ------------------------------------------------------------------------
     Pinning & Recents
     ------------------------------------------------------------------------ */

  function updatePinnedCount() {
    el.countPinned.textContent = state.pinnedIds.size;
  }

  function updateActivePinButton() {
    if (!state.selectedItem) return;
    const isPinned = state.pinnedIds.has(state.selectedItem.id);
    el.pinActiveBtn.classList.toggle('is-pinned', isPinned);
    el.pinActiveBtn.setAttribute('aria-pressed', String(isPinned));
    el.pinActiveLabel.textContent = isPinned ? 'Pinned' : 'Pin';
  }

  function togglePin(id) {
    if (state.pinnedIds.has(id)) {
      state.pinnedIds.delete(id);
      showToast('Removed from Pinned');
    } else {
      state.pinnedIds.add(id);
      showToast('Pinned for quick access');
    }
    saveStorage(STORAGE.pinned, [...state.pinnedIds]);
    updatePinnedCount();
    updateActivePinButton();

    if (state.activeGroup === 'pinned') {
      renderModalityFilters();
      applyFiltersAndRender();
    } else {
      const rowBtn = el.templateList.querySelector(`.tpl-item[data-id="${CSS.escape(id)}"] [data-action="pin"]`);
      if (rowBtn) rowBtn.classList.toggle('is-pinned', state.pinnedIds.has(id));
    }
  }

  function recordRecent(item) {
    const entry = {
      id: item.id,
      group: item.group,
      name: item.name,
      modality: item.modality,
    };
    state.recentEntries = [
      entry,
      ...state.recentEntries.filter((r) => r.id !== item.id),
    ].slice(0, 5);
    saveStorage(STORAGE.recent, state.recentEntries);
    renderRecent();
  }

  function renderRecent() {
    if (!state.recentEntries.length) {
      el.recentBlock.classList.add('hidden');
      return;
    }
    el.recentBlock.classList.remove('hidden');
    el.recentList.innerHTML = '';

    for (const r of state.recentEntries) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'recent-btn';
      btn.innerHTML = `
        <span class="mod-badge mod-${escapeHtml(r.modality)}">${escapeHtml(r.modality)}</span>
        <span class="recent-btn-text">${escapeHtml(r.name)}</span>
      `;
      btn.addEventListener('click', async () => {
        if (r.group === 'hash') {
          await ensureHashLoaded();
        }
        const pool = r.group === 'hash' ? state.hash : state.standard;
        const found = pool.find((x) => x.id === r.id);
        if (found) {
          if (state.activeGroup !== r.group) {
            await switchGroup(r.group, false);
          }
          selectTemplate(found);
        }
      });
      el.recentList.appendChild(btn);
    }
  }

  /* ------------------------------------------------------------------------
     Clipboard Helper
     ------------------------------------------------------------------------ */

  async function copyText(text, okMsg) {
    try {
      await navigator.clipboard.writeText(text);
      showToast(okMsg);
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      showToast(okMsg);
    }
  }

  /* ------------------------------------------------------------------------
     Event Wiring
     ------------------------------------------------------------------------ */

  function wireEvents() {
    el.themeToggle.addEventListener('click', () => {
      const cur = document.documentElement.getAttribute('data-theme');
      applyTheme(cur === 'dark' ? 'light' : 'dark');
    });

    el.tabStandard.addEventListener('click', () => switchGroup('standard'));
    el.tabHash.addEventListener('click', () => switchGroup('hash'));
    el.tabPinned.addEventListener('click', () => switchGroup('pinned'));

    el.searchInput.addEventListener('input', () => {
      state.query = el.searchInput.value;
      const hasVal = state.query.length > 0;
      el.searchBox.classList.toggle('has-value', hasVal);
      el.searchClear.classList.toggle('hidden', !hasVal);
      applyFiltersAndRender();
    });

    el.searchClear.addEventListener('click', () => {
      state.query = '';
      el.searchInput.value = '';
      el.searchBox.classList.remove('has-value');
      el.searchClear.classList.add('hidden');
      el.searchInput.focus();
      applyFiltersAndRender();
    });

    el.emptyResetBtn.addEventListener('click', () => {
      if (
        (state.activeGroup === 'pinned' && state.pinnedIds.size === 0) ||
        (state.activeGroup === 'hash' && !state.hashLoaded)
      ) {
        switchGroup('standard', false);
        return;
      }
      state.query = '';
      state.activeModality = 'ALL';
      el.searchInput.value = '';
      el.searchBox.classList.remove('has-value');
      el.searchClear.classList.add('hidden');
      renderModalityFilters();
      applyFiltersAndRender();
    });

    el.emptySwitchBtn.addEventListener('click', () => {
      const target = state.activeGroup === 'standard' ? 'hash' : 'standard';
      switchGroup(target, true);
    });

    document.querySelectorAll('[data-quick-group]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const g = btn.dataset.quickGroup;
        const m = btn.dataset.quickMod;
        await switchGroup(g, false);
        if (m && m !== 'ALL') {
          state.activeModality = m;
          renderModalityFilters();
          applyFiltersAndRender();
        }
        el.searchInput.focus();
      });
    });

    el.mobileBackBtn.addEventListener('click', () => {
      el.shell.classList.remove('mobile-viewer-open');
    });

    el.engineOffice.addEventListener('click', () => {
      state.viewerEngine = 'office';
      saveStorage(STORAGE.engine, 'office');
      syncEngineButtons();
      if (state.selectedItem) loadIframe(state.selectedItem);
    });

    el.engineGoogle.addEventListener('click', () => {
      state.viewerEngine = 'google';
      saveStorage(STORAGE.engine, 'google');
      syncEngineButtons();
      if (state.selectedItem) loadIframe(state.selectedItem);
    });

    el.reloadViewerBtn.addEventListener('click', () => {
      if (state.selectedItem) loadIframe(state.selectedItem, true);
    });

    el.pinActiveBtn.addEventListener('click', () => {
      if (state.selectedItem) togglePin(state.selectedItem.id);
    });

    el.copyHeadingBtn.addEventListener('click', () => {
      if (state.selectedItem) copyText(state.selectedItem.name, 'Heading copied');
    });

    el.copyLinkBtn.addEventListener('click', () => {
      if (state.selectedItem) copyText(getAbsoluteDocUrl(state.selectedItem), '.docx URL copied');
    });

    el.noticeCopyUrlBtn.addEventListener('click', () => {
      if (state.selectedItem) copyText(state.selectedItem.file, 'File path copied');
    });

    el.docIframe.addEventListener('load', () => {
      clearTimeout(loadFallbackTimer);
      el.viewerLoading.classList.add('hidden');
    });

    // Global Keyboard Shortcuts
    document.addEventListener('keydown', (e) => {
      const targetTag = (e.target && e.target.tagName) || '';
      const inInput = targetTag === 'INPUT' || targetTag === 'TEXTAREA';

      if (e.key === '/' && !inInput) {
        e.preventDefault();
        el.searchInput.focus();
        el.searchInput.select();
        return;
      }

      if (e.key === 'Escape') {
        if (el.shell.classList.contains('mobile-viewer-open')) {
          el.shell.classList.remove('mobile-viewer-open');
        } else if (state.query) {
          el.searchClear.click();
        }
        return;
      }

      if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && state.filtered.length > 0) {
        if (inInput && e.key === 'ArrowUp') return;
        e.preventDefault();
        const curIdx = state.filtered.findIndex((it) => it.id === state.selectedId);
        let nextIdx = 0;
        if (e.key === 'ArrowDown') {
          nextIdx = curIdx < 0 ? 0 : Math.min(curIdx + 1, state.filtered.length - 1);
        } else {
          nextIdx = curIdx <= 0 ? 0 : curIdx - 1;
        }
        const nextItem = state.filtered[nextIdx];
        selectTemplate(nextItem);
        const row = el.templateList.querySelector(`.tpl-item[data-id="${CSS.escape(nextItem.id)}"]`);
        if (row) row.scrollIntoView({ block: 'nearest' });
        return;
      }

      if (e.key === 'Enter' && inInput && state.filtered.length > 0) {
        e.preventDefault();
        selectTemplate(state.filtered[0]);
      }
    });
  }

  initTheme();
  wireEvents();
  initData();
})();
