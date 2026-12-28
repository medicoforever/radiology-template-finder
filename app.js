/* ==========================================================================
   RadTemplate — Fast Heading-Only Radiology Template Finder
   - Strictly heading-only search index (zero body content indexed/searched).
   - Standard (72 non-#) loads by default; # Templates (228) lazy-load on demand.
   - Instant client-side DOCX reader (~100ms, zero external viewer latency).
   - Optional RTF Editor (rich formatting + Save .rtf + Copy formatted).
   - Mobile-fixed Open in Word (ms-word: deep link + Web Share .docx API).
   ========================================================================== */

(() => {
  'use strict';

  const STORAGE = {
    theme: 'radtpl_theme_v1',
    pinned: 'radtpl_pinned_v1',
    recent: 'radtpl_recent_v1',
    mode: 'radtpl_view_mode_v1',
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

    viewMode: loadStorage(STORAGE.mode, 'instant'), // 'instant' | 'rtf' | 'office' | 'google'
    rtfFont: 'Calibri',
    rtfSize: 11,
    rtfDrafts: new Map(), // id -> { html, dirty }
    docxCache: new Map(), // id -> { buffer, blobUrl, html, hasImages, ms }
    inflightDocPromise: null,

    pinnedIds: new Set(loadStorage(STORAGE.pinned, [])),
    recentEntries: loadStorage(STORAGE.recent, []),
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
    viewerSpeed: document.getElementById('viewer-speed'),
    viewerTitle: document.getElementById('viewer-title'),
    viewerAltTitle: document.getElementById('viewer-alt-title'),
    pinActiveBtn: document.getElementById('pin-active-btn'),

    modeInstant: document.getElementById('mode-instant'),
    modeRtf: document.getElementById('mode-rtf'),
    modeOffice: document.getElementById('mode-office'),
    modeGoogle: document.getElementById('mode-google'),

    copyDocBtn: document.getElementById('copy-doc-btn'),
    copyDocLabel: document.getElementById('copy-doc-label'),
    shareDocxBtn: document.getElementById('share-docx-btn'),
    openWordTab: document.getElementById('open-word-tab'),
    openWordLabel: document.getElementById('open-word-label'),
    downloadRtfBtn: document.getElementById('download-rtf-btn'),
    downloadDocxBtn: document.getElementById('download-docx-btn'),

    rtfToolbar: document.getElementById('rtf-toolbar'),
    rtfFont: document.getElementById('rtf-font'),
    rtfSize: document.getElementById('rtf-size'),
    rtfCopyPlainBtn: document.getElementById('rtf-copy-plain-btn'),
    rtfPrintBtn: document.getElementById('rtf-print-btn'),
    rtfResetBtn: document.getElementById('rtf-reset-btn'),

    viewerLoading: document.getElementById('viewer-loading'),
    viewerLoadingText: document.getElementById('viewer-loading-text'),
    nativeDocWrap: document.getElementById('native-doc-wrap'),
    docImageBanner: document.getElementById('doc-image-banner'),
    rtfDirtyBanner: document.getElementById('rtf-dirty-banner'),
    rtfWordCount: document.getElementById('rtf-word-count'),
    docPaper: document.getElementById('doc-paper'),

    viewerLocalNotice: document.getElementById('viewer-localhost-notice'),
    noticeInstantBtn: document.getElementById('notice-instant-btn'),
    docIframe: document.getElementById('doc-iframe'),
    viewerFilePath: document.getElementById('viewer-file-path'),
    copyHeadingBtn: document.getElementById('copy-heading-btn'),
    copyLinkBtn: document.getElementById('copy-link-btn'),
    toast: document.getElementById('toast'),
  };

  let toastTimer = null;
  let loadFallbackTimer = null;
  let activeSelectToken = 0;

  /* ------------------------------------------------------------------------
     Helpers: Platform, Storage, Theme, Toast
     ------------------------------------------------------------------------ */

  function isMobileDevice() {
    const ua = navigator.userAgent || '';
    return /Android|iPhone|iPad|iPod|Mobile/i.test(ua) ||
      (window.matchMedia && window.matchMedia('(pointer: coarse) and (max-width: 900px)').matches);
  }

  function isLocalHost() {
    const h = location.hostname;
    return !h || h === 'localhost' || h === '127.0.0.1' || h === '::1' || location.protocol === 'file:';
  }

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
    applyTheme(saved === 'dark' ? 'dark' : 'light');
  }

  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.toast.classList.remove('is-visible');
    }, 2100);
  }

  function sanitizeFilename(name, ext) {
    const base = String(name || 'report')
      .replace(/^#\s*/, '')
      .replace(/[^a-zA-Z0-9._ -]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 80) || 'report';
    return `${base}.${ext}`;
  }

  function formatBytes(bytes) {
    if (!bytes) return '';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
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
    const combined = state.hashLoaded ? [...state.standard, ...state.hash] : [...state.standard];
    return combined.filter((it) => state.pinnedIds.has(it.id));
  }

  /* ------------------------------------------------------------------------
     Heading-Only Search Engine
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
      variants.add('us'); variants.add('usg'); variants.add('ultrasound');
    }
    if (t === 'xray' || t === 'dx' || t === 'radiograph') {
      variants.add('x'); variants.add('ray'); variants.add('dx');
    }
    if (t === 'ls' || t === 'lumbosacral') {
      variants.add('ls'); variants.add('lumbosacral');
    }
    if (t === 'dorsolumbar' || t === 'dl') {
      variants.add('dl'); variants.add('dorsolumbar');
    }
    if (t === 'mammo' || t === 'mammogram' || t === 'mg') {
      variants.add('mammo'); variants.add('mammogram'); variants.add('mg');
    }
    if (t === 'angio' || t === 'angiography' || t === 'angiogram') {
      variants.add('angio'); variants.add('angiography'); variants.add('angiogram');
    }
    if (t === 'plain' || t === 'ncct') {
      variants.add('plain'); variants.add('ncct');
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
    const combinedNorm = `${nameNorm} ${altNorm} ${item.modality.toLowerCase()}`;

    for (const tok of rawTokens) {
      const variants = expandTokenVariants(tok);
      if (!variants.some((v) => combinedNorm.includes(v))) return 0;
    }

    let score = 10;
    if (nameNorm.includes(normQuery)) score += 30;
    if (nameNorm.replace(/^#\s*/, '').startsWith(normQuery)) score += 25;
    if (rawTokens.every((tok) => expandTokenVariants(tok).some((v) => nameNorm.includes(v)))) {
      score += 18;
    }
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

    const patternParts = terms.map((t) => (t.toLowerCase() === 'ct' ? 'c\\.?\\s*t\\.?' : t));
    return safe.replace(new RegExp(`(${patternParts.join('|')})`, 'gi'), '<mark>$1</mark>');
  }

  /* ------------------------------------------------------------------------
     Filtering & Rendering
     ------------------------------------------------------------------------ */

  function renderModalityFilters() {
    const pool = getActivePoolItems();
    const counts = {};
    for (const item of pool) counts[item.modality] = (counts[item.modality] || 0) + 1;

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
      if (score > 0) matched.push({ item, score });
    }
    if (q) {
      matched.sort((a, b) => (b.score !== a.score ? b.score - a.score : a.item.name.localeCompare(b.item.name)));
    }
    state.filtered = matched.map((m) => m.item);
    renderTemplateList();
  }

  function renderTemplateList() {
    const q = state.query.trim();
    const poolLabel =
      state.activeGroup === 'standard' ? 'standard' : state.activeGroup === 'hash' ? '# archive' : 'pinned';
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
          if (actionEl.dataset.action === 'pin') togglePin(item.id);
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
      }
    }

    state.activeModality = 'ALL';
    renderModalityFilters();
    applyFiltersAndRender();
    el.resultsScroll.scrollTop = 0;
  }

  /* ------------------------------------------------------------------------
     Fast Cached DOCX Fetch + Parse
     ------------------------------------------------------------------------ */

  async function fetchAndParseDocx(item) {
    const cached = state.docxCache.get(item.id);
    if (cached) return { ...cached, fromCache: true };

    const t0 = performance.now();
    const res = await fetch(item.file, { cache: 'force-cache' });
    if (!res.ok) throw new Error(`HTTP ${res.status} fetching .docx`);
    const buffer = await res.arrayBuffer();
    const parsed = await window.RadDocxRtf.parseDocxArrayBuffer(buffer);
    const ms = Math.max(1, Math.round(performance.now() - t0));

    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    const entry = {
      buffer,
      blob,
      blobUrl: URL.createObjectURL(blob),
      html: parsed.html,
      hasImages: parsed.hasImages,
      ms,
    };
    state.docxCache.set(item.id, entry);
    return { ...entry, fromCache: false };
  }

  /* ------------------------------------------------------------------------
     Viewer Modes: Instant View | RTF Editor | MS Word | Google
     ------------------------------------------------------------------------ */

  function getAbsoluteDocUrl(item) {
    return new URL(item.file, location.href).href;
  }

  function updateOpenWordLink(item) {
    const absUrl = getAbsoluteDocUrl(item);
    if (isMobileDevice()) {
      // Native Microsoft Word app deep link (reliable on Android/iOS)
      el.openWordTab.href = `ms-word:ofv|u|${absUrl}`;
      el.openWordTab.removeAttribute('target');
      el.openWordLabel.textContent = 'Word App';
      el.openWordTab.title = 'Open directly in Microsoft Word mobile app';
    } else {
      el.openWordTab.href = `https://view.officeapps.live.com/op/view.aspx?src=${encodeURIComponent(absUrl)}`;
      el.openWordTab.setAttribute('target', '_blank');
      el.openWordLabel.textContent = 'Open in Word';
      el.openWordTab.title = 'Open in Microsoft Word Online (new tab)';
    }

    // Show Share button on mobile / browsers supporting Web Share API
    const canWebShare = typeof navigator.share === 'function';
    el.shareDocxBtn.classList.toggle('hidden', !canWebShare);
  }

  function syncModeTabs() {
    [
      [el.modeInstant, 'instant'],
      [el.modeRtf, 'rtf'],
      [el.modeOffice, 'office'],
      [el.modeGoogle, 'google'],
    ].forEach(([btn, mode]) => {
      const active = state.viewMode === mode;
      btn.classList.toggle('is-active', active);
      btn.setAttribute('aria-selected', String(active));
    });

    const isRtf = state.viewMode === 'rtf';
    el.rtfToolbar.classList.toggle('hidden', !isRtf);
    el.downloadRtfBtn.classList.toggle('hidden', !isRtf);
    el.docPaper.contentEditable = isRtf ? 'true' : 'false';
    el.docPaper.classList.toggle('is-editing', isRtf);
    el.copyDocLabel.textContent = isRtf ? 'Copy Formatted' : 'Copy';
  }

  function updateWordCount() {
    const text = (el.docPaper.innerText || '').trim();
    const words = text ? text.split(/\s+/).length : 0;
    el.rtfWordCount.textContent = `${words} words`;
  }

  function applyRtfTypography() {
    el.docPaper.style.fontFamily = `'${state.rtfFont}', -apple-system, BlinkMacSystemFont, 'Segoe UI', Arial, sans-serif`;
    el.docPaper.style.fontSize = `${state.rtfSize}pt`;
  }

  async function renderSelectedMode(item) {
    const token = ++activeSelectToken;
    clearTimeout(loadFallbackTimer);
    syncModeTabs();

    if (state.viewMode === 'instant' || state.viewMode === 'rtf') {
      el.docIframe.classList.add('hidden');
      el.docIframe.src = 'about:blank';
      el.viewerLocalNotice.classList.add('hidden');
      el.nativeDocWrap.classList.remove('hidden');

      const cached = state.docxCache.get(item.id);
      if (!cached) {
        el.viewerLoadingText.textContent = 'Opening report…';
        el.viewerLoading.classList.remove('hidden');
        el.viewerSpeed.classList.add('hidden');
      }

      try {
        const doc = await fetchAndParseDocx(item);
        if (token !== activeSelectToken) return;

        el.viewerLoading.classList.add('hidden');
        el.viewerSpeed.textContent = doc.fromCache ? 'instant' : `${doc.ms} ms`;
        el.viewerSpeed.classList.remove('hidden');

        const draft = state.rtfDrafts.get(item.id);
        el.docPaper.innerHTML = draft ? draft.html : doc.html;
        applyRtfTypography();
        el.docImageBanner.classList.toggle('hidden', !doc.hasImages);
        el.rtfDirtyBanner.classList.toggle('hidden', !(state.viewMode === 'rtf' && draft && draft.dirty));
        if (state.viewMode === 'rtf') updateWordCount();
        el.nativeDocWrap.scrollTop = 0;
      } catch (err) {
        if (token !== activeSelectToken) return;
        el.viewerLoading.classList.add('hidden');
        el.docImageBanner.classList.add('hidden');
        el.rtfDirtyBanner.classList.add('hidden');
        el.docPaper.innerHTML = `<p><strong>Could not render preview locally.</strong></p><p>${escapeHtml(err.message || '')}</p><p>Tap <strong>.docx</strong> to download or switch to the <strong>Google</strong> / <strong>MS Word</strong> tab.</p>`;
      }
      return;
    }

    // External lazy viewers (MS Word Online / Google Docs)
    el.nativeDocWrap.classList.add('hidden');
    el.viewerSpeed.classList.add('hidden');

    if (isLocalHost()) {
      el.viewerLoading.classList.add('hidden');
      el.docIframe.classList.add('hidden');
      el.docIframe.src = 'about:blank';
      el.viewerLocalNotice.classList.remove('hidden');
      return;
    }

    el.viewerLocalNotice.classList.add('hidden');
    el.docIframe.classList.remove('hidden');
    el.viewerLoadingText.textContent =
      state.viewMode === 'google' ? 'Loading Google Viewer…' : 'Loading Microsoft Word Online…';
    el.viewerLoading.classList.remove('hidden');

    const absEncoded = encodeURIComponent(getAbsoluteDocUrl(item));
    const url =
      state.viewMode === 'google'
        ? `https://docs.google.com/gview?url=${absEncoded}&embedded=true`
        : `https://view.officeapps.live.com/op/embed.aspx?src=${absEncoded}`;
    el.docIframe.src = url;

    loadFallbackTimer = setTimeout(() => {
      el.viewerLoading.classList.add('hidden');
    }, 6500);
  }

  function selectTemplate(item) {
    state.selectedId = item.id;
    state.selectedItem = item;

    el.templateList.querySelectorAll('.tpl-item').forEach((node) => {
      const sel = node.dataset.id === item.id;
      node.classList.toggle('is-selected', sel);
      node.setAttribute('aria-selected', String(sel));
    });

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

    el.viewerFilePath.textContent = item.file;
    updateOpenWordLink(item);
    updateActivePinButton();
    renderSelectedMode(item);
    recordRecent(item);
  }

  function setViewMode(mode) {
    state.viewMode = mode;
    saveStorage(STORAGE.mode, mode);
    if (state.selectedItem) {
      renderSelectedMode(state.selectedItem);
    } else {
      syncModeTabs();
    }
  }

  /* ------------------------------------------------------------------------
     Fast Downloads & Share (.docx from cache, .rtf generated in-memory)
     ------------------------------------------------------------------------ */

  function triggerDownloadUrl(url, filename) {
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
  }

  async function downloadCurrentDocx() {
    const item = state.selectedItem;
    if (!item) return;
    const filename = sanitizeFilename(item.name, 'docx');
    const cached = state.docxCache.get(item.id);
    if (cached && cached.blobUrl) {
      // Zero-latency instant download from in-memory cache!
      triggerDownloadUrl(cached.blobUrl, filename);
      showToast('Downloaded .docx (instant)');
      return;
    }
    triggerDownloadUrl(item.file, filename);
    showToast('Downloading .docx…');
  }

  function downloadCurrentRtf() {
    const item = state.selectedItem;
    if (!item) return;
    const rtf = window.RadDocxRtf.htmlToRtf(el.docPaper, state.rtfFont, state.rtfSize);
    const blob = new Blob([rtf], { type: 'application/rtf;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    triggerDownloadUrl(url, sanitizeFilename(item.name, 'rtf'));
    setTimeout(() => URL.revokeObjectURL(url), 4000);
    showToast('Saved .rtf file');
  }

  async function shareCurrentDocx() {
    const item = state.selectedItem;
    if (!item || typeof navigator.share !== 'function') return;
    try {
      const doc = await fetchAndParseDocx(item);
      const file = new File([doc.blob], sanitizeFilename(item.name, 'docx'), {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      if (typeof navigator.canShare === 'function' && navigator.canShare({ files: [file] })) {
        await navigator.share({ title: item.name, files: [file] });
      } else {
        await navigator.share({ title: item.name, url: getAbsoluteDocUrl(item) });
      }
    } catch (err) {
      if (err && err.name !== 'AbortError') {
        showToast('Share cancelled or unavailable');
      }
    }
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
    el.pinActiveBtn.title = isPinned ? 'Unpin template' : 'Pin template';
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
    const entry = { id: item.id, group: item.group, name: item.name, modality: item.modality };
    state.recentEntries = [entry, ...state.recentEntries.filter((r) => r.id !== item.id)].slice(0, 5);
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
        if (r.group === 'hash') await ensureHashLoaded();
        const pool = r.group === 'hash' ? state.hash : state.standard;
        const found = pool.find((x) => x.id === r.id);
        if (found) {
          if (state.activeGroup !== r.group) await switchGroup(r.group, false);
          selectTemplate(found);
        }
      });
      el.recentList.appendChild(btn);
    }
  }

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
      switchGroup(state.activeGroup === 'standard' ? 'hash' : 'standard', true);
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

    // View mode switcher
    el.modeInstant.addEventListener('click', () => setViewMode('instant'));
    el.modeRtf.addEventListener('click', () => setViewMode('rtf'));
    el.modeOffice.addEventListener('click', () => setViewMode('office'));
    el.modeGoogle.addEventListener('click', () => setViewMode('google'));
    el.noticeInstantBtn.addEventListener('click', () => setViewMode('instant'));

    // Primary actions
    el.pinActiveBtn.addEventListener('click', () => {
      if (state.selectedItem) togglePin(state.selectedItem.id);
    });

    el.copyDocBtn.addEventListener('click', async () => {
      if (!state.selectedItem) return;
      try {
        const rich = await window.RadDocxRtf.copyRichHtmlAndText(el.docPaper);
        showToast(rich ? 'Copied formatted report' : 'Copied report text');
      } catch {
        showToast('Could not copy report');
      }
    });

    el.shareDocxBtn.addEventListener('click', shareCurrentDocx);
    el.downloadDocxBtn.addEventListener('click', downloadCurrentDocx);
    el.downloadRtfBtn.addEventListener('click', downloadCurrentRtf);

    el.copyHeadingBtn.addEventListener('click', () => {
      if (state.selectedItem) copyText(state.selectedItem.name, 'Heading copied');
    });

    el.copyLinkBtn.addEventListener('click', () => {
      if (state.selectedItem) copyText(getAbsoluteDocUrl(state.selectedItem), '.docx URL copied');
    });

    el.docIframe.addEventListener('load', () => {
      clearTimeout(loadFallbackTimer);
      el.viewerLoading.classList.add('hidden');
    });

    // RTF Toolbar commands
    el.rtfToolbar.querySelectorAll('[data-cmd]').forEach((btn) => {
      btn.addEventListener('mousedown', (e) => e.preventDefault()); // keep editor focus/selection
      btn.addEventListener('click', () => {
        document.execCommand(btn.dataset.cmd, false, null);
        saveDraftFromDom();
        el.docPaper.focus();
      });
    });

    el.rtfFont.addEventListener('change', () => {
      state.rtfFont = el.rtfFont.value;
      applyRtfTypography();
    });

    el.rtfSize.addEventListener('change', () => {
      state.rtfSize = parseInt(el.rtfSize.value, 10) || 11;
      applyRtfTypography();
    });

    el.rtfCopyPlainBtn.addEventListener('click', () => {
      const txt = (el.docPaper.innerText || '').replace(/\n{3,}/g, '\n\n').trim();
      copyText(txt, 'Plain text copied');
    });

    el.rtfPrintBtn.addEventListener('click', () => window.print());

    el.rtfResetBtn.addEventListener('click', () => {
      if (!state.selectedItem) return;
      const cached = state.docxCache.get(state.selectedItem.id);
      if (!cached) {
        if (state.selectedItem) renderSelectedMode(state.selectedItem);
        return;
      }
      state.rtfDrafts.delete(state.selectedItem.id);
      el.docPaper.innerHTML = cached.html;
      el.rtfDirtyBanner.classList.add('hidden');
      updateWordCount();
      showToast('Reset to original template');
    });

    function saveDraftFromDom() {
      if (!state.selectedItem || state.viewMode !== 'rtf') return;
      state.rtfDrafts.set(state.selectedItem.id, { html: el.docPaper.innerHTML, dirty: true });
      el.rtfDirtyBanner.classList.remove('hidden');
      updateWordCount();
    }

    el.docPaper.addEventListener('input', saveDraftFromDom);

    // Global Keyboard Shortcuts (never hijack keys while editing inside RTF Editor!)
    document.addEventListener('keydown', (e) => {
      const target = e.target;
      const tag = (target && target.tagName) || '';
      const inInput = tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT';
      const inEditor = Boolean(target && target.isContentEditable);

      if (inEditor) return;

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
        const nextIdx =
          e.key === 'ArrowDown'
            ? curIdx < 0 ? 0 : Math.min(curIdx + 1, state.filtered.length - 1)
            : curIdx <= 0 ? 0 : curIdx - 1;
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
