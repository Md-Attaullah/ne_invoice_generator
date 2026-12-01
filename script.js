(function(){
  /* ----------------------------- 1) THEME ----------------------------- */
  const THEME_KEY='nusrat.theme';
  const prefersDark = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches;
  function applyTheme(t){ document.documentElement.setAttribute('data-theme', t); }
  function curTheme(){ return document.documentElement.getAttribute('data-theme') || 'light'; }
  function updateThemeBtn(){
    const b=document.getElementById('themeToggle'); if(!b) return;
    const isDark = curTheme()==='dark';
    b.textContent = isDark ? '☀️ Light Mode' : '🌙 Dark Mode';
  }
  (function initTheme(){
    const saved = localStorage.getItem(THEME_KEY);
    applyTheme(saved || (prefersDark ? 'dark' : 'light'));
    updateThemeBtn();
  })();
  const themeToggleBtn = document.getElementById('themeToggle');
  if (themeToggleBtn){
    themeToggleBtn.addEventListener('click', ()=>{
      const next = curTheme()==='dark' ? 'light' : 'dark';
      applyTheme(next); localStorage.setItem(THEME_KEY, next); updateThemeBtn();
    });
  }

  /* ----------------------------- 2) CONFIG ----------------------------- */
  const LINKS = {
    instagram: "https://www.instagram.com/nusrat_enterprises/",
    waChannel: "https://whatsapp.com/channel/0029VaTqsgN5Ui2gpzD62D06",
    googleFeedback: "https://tinyurl.com/NeRating"
  };
  const WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbwDh3hVYOpAOa12sOPpfpC0IORb6HswDBiAS-OMIZ9cu2GH4evGu5nld5_2HAC3ayOg/exec';
  const AUTH_TOKEN  = '9705322252';
  const ITEM_OPTIONS=["Shirt","Tshirt","Jean","Cargo Pant","Formal Pant","Track","Half Pant","Under Wear","Vest"];
  const NAME_MAX = 15;

  // ✅ Seller GST number (used only when GST toggle is ON)
  const GSTIN = '21ABCDE1234F1Z5'; // <-- replace with your real GSTIN or set '' to hide

  /* ----------------------------- 3) EL REFS ----------------------------- */
  const els={
    itemsList:document.getElementById('itemsList'),
    itemsPreviewRows:document.getElementById('itemsPreviewRows'),
    itemsLivePreview:document.getElementById('itemsLivePreview'),
    reviewModal:document.getElementById('reviewModal'),
    reviewDetails:document.getElementById('reviewDetails'),
    reviewProceedBtn:document.getElementById('reviewProceedBtn'),
    reviewUpdateBtn:document.getElementById('reviewUpdateBtn'),
    reviewClose:document.getElementById('reviewClose'),
    quickline:document.getElementById('quickline'),
    quicklineForm:document.getElementById('quicklineForm'),
    fabAdd:document.getElementById('fabAdd'),
    invoiceNumber:document.getElementById('invoiceNumber'),
    invoiceDate:document.getElementById('invoiceDate'),
    customerName:document.getElementById('customerName'),
    customerPhone:document.getElementById('customerPhone'),
    phoneError:document.getElementById('phoneError'),
    pickContactBtn:document.getElementById('pickContactBtn'),
    saleType:document.getElementById('saleType'),
    subtotal:document.getElementById('subtotal'),
    itemsBreakdown:document.getElementById('itemsBreakdown'),
    itemsCountQty:document.getElementById('itemsCountQty'),
    taxRate:document.getElementById('taxRate'),
    flatDiscount:document.getElementById('flatDiscount'),
    grandTotal:document.getElementById('grandTotal'),
    paymentMode:document.getElementById('paymentMode'), // hidden input that stores selected mode
    paidAmount:document.getElementById('paidAmount'),
    paidError:document.getElementById('paidError'),
    dueAmount:document.getElementById('dueAmount'),
    previewCard:document.getElementById('previewCard'),
    invoicePreview:document.getElementById('invoicePreview'),
    monoRender:document.getElementById('monoRender'),
    whatsAppBtn: document.getElementById('whatsAppBtn'),
    waInvoiceBtn: document.getElementById('waInvoiceBtn'),
    saveBtn: document.getElementById('saveToSheetBtn'),
    printBtn: document.getElementById('printBtn'),
    previewBtn: document.getElementById('previewBtn'),
    copyBtn: document.getElementById('copyBtn'),
    clearItemsBtn: document.getElementById('clearItemsBtn'),
    vcfBtn: document.getElementById('vcfBtn'),
    completeBtn: document.querySelector('.complete-btn'),
    /* Stats elements */
    previewCustomerStats: document.getElementById('previewCustomerStats'),
    inlineCustomerStats: document.getElementById('inlineCustomerStats')
  };
  // GST toggle element
  const gstToggle = document.getElementById('gstToggle');

  /* ----------------------------- 3a) COUPON TOGGLE ----------------------------- */
  const couponToggle = document.getElementById('couponToggle');
  function couponIsOn() {
    return !!couponToggle && !!couponToggle.checked;
  }
  if (couponToggle) {
    couponToggle.addEventListener('change', () => {
      if (els.previewCard && els.previewCard.style.display !== 'none') {
        renderPreview();
      }
    });
  }
  // Unified coupon value rule: >= 500 → 50 (including >= 1000)
  function couponValueFor(grand) {
    if (grand >= 500) return 50;
    return 0;
  }

  /* ----------------------------- 3b) GST TOGGLE ----------------------------- */
  if (gstToggle) {
    gstToggle.addEventListener('change', () => {
      // If user turns GST on and rate is 0 → set a friendly default (5%)
      if (gstToggle.checked && Number(els.taxRate.value || 0) === 0) {
        els.taxRate.value = '5';
      }
      recalc();
      if (els.previewCard && els.previewCard.style.display !== 'none') {
        renderPreview();
      }
    });
  }

  /* ----------------------------- 4) SALE TYPE ----------------------------- */
  (function wireSaleTypeSegments(){
    const group = document.getElementById('saleTypeGroup');
    if (!group) return;
    const labels = Array.from(group.querySelectorAll('label.seg'));
    const radios  = Array.from(group.querySelectorAll('input[type="radio"][name="saleTypeRadio"]'));
    function setActiveByValue(val){
      labels.forEach(l => l.classList.remove('active'));
      const match = radios.find(r => r.value === val);
      if (match){
        const label = match.closest('label.seg');
        if (label) label.classList.add('active');
        const hidden = document.getElementById('saleType');
        if (hidden) hidden.value = val;
      }
    }
    radios.forEach(r => { r.checked = false; });
    els.saleType.value = '';
    labels.forEach(l => l.classList.remove('active'));
    radios.forEach(radio => {
      radio.addEventListener('change', () =>{
        if (radio.checked){
          setActiveByValue(radio.value);
          persist();
          if (typeof renderOfferBanner === 'function') renderOfferBanner(els.customerPhone.value);
        }
      });
    });
  })();

  /* ----------------------------- 5) HELPERS ----------------------------- */
  const pad2=n=>String(n).padStart(2,'0');
  function genInvoice() {
    // e.g., NEddyyyymmhhmm
    const d = new Date();
    const dd = pad2(d.getDate());
    const mm = pad2(d.getMonth() + 1);
    const yyyy = d.getFullYear();
    const hh = pad2(d.getHours());
    const min = pad2(d.getMinutes());
    return `NE${dd}${yyyy}${mm}${hh}${min}`;
  }
  function toNumber(v){ const n=parseFloat(v); return Number.isFinite(n) ? n : 0; }
  function fit(text, len){ let t=String(text||'').replace(/\s+/g,' ').trim(); return t.length>len ? t.slice(0,len-1)+'…' : t.padEnd(len,' '); }
  function p2(n, width){ return String(n.toFixed(2)).padStart(width,' '); }
  const RECEIPT_MM = 107;
  const mmToPx = mm => Math.round(mm * 96 / 25.4);
  const mmToPt = mm => (mm * 72 / 25.4);
  function setBtnLoading(btn, loading, loadingText, normalText){
    if(!btn) return;
    const textEl = btn.querySelector('.btn-text');
    const spin = btn.querySelector('.spinner');
    if(loading){
      btn.classList.add('loading'); btn.disabled = true;
      if (textEl && loadingText) textEl.textContent = loadingText;
      if (spin) spin.style.display='inline-block';
    } else {
      btn.classList.remove('loading'); btn.disabled = false;
      if (textEl && normalText) textEl.textContent = normalText;
      if (spin) spin.style.display='none';
    }
  }

  /* ---- TOAST NOTIFICATION (success / error / info) ---- */
  (function injectToastStyles(){
    const st = document.createElement('style');
    st.textContent = `
      #toastHost{position:fixed;left:0;right:0;top:calc(env(safe-area-inset-top,0px) + 12px);display:flex;flex-direction:column;align-items:center;gap:8px;z-index:100000;pointer-events:none;padding:0 12px;}
      .toast{pointer-events:auto;max-width:520px;width:100%;padding:12px 16px;border-radius:12px;font-size:15px;font-weight:600;line-height:1.35;color:#fff;box-shadow:0 8px 24px rgba(0,0,0,.28);opacity:0;transform:translateY(-12px);transition:opacity .25s ease,transform .25s ease;word-break:break-word;}
      .toast.show{opacity:1;transform:translateY(0);}
      .toast.success{background:#16a34a;}
      .toast.error{background:#dc2626;}
      .toast.info{background:#2563eb;}
    `;
    document.head.appendChild(st);
  })();
  function showToast(message, type = 'info', ms = 3500){
    let host = document.getElementById('toastHost');
    if (!host){ host = document.createElement('div'); host.id = 'toastHost'; document.body.appendChild(host); }
    const t = document.createElement('div');
    t.className = 'toast ' + type;
    t.setAttribute('role', type === 'error' ? 'alert' : 'status');
    t.textContent = message;
    host.appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    const close = () => { t.classList.remove('show'); setTimeout(() => t.remove(), 300); };
    t.addEventListener('click', close);
    setTimeout(close, ms);
  }

  /* ---- AUTO UPPERCASE for all text inputs ---- */
  function shouldUpper(el){
    if (!el || !el.tagName) return false;
    const tag = el.tagName;
    if (tag === 'TEXTAREA') return true;
    if (tag !== 'INPUT') return false;
    const type = (el.getAttribute('type') || 'text').toLowerCase();
    return type === 'text' || type === 'search';
  }
  // Capture phase => runs BEFORE the field's own input handlers,
  // so they always see the already-uppercased value.
  document.addEventListener('input', (e) => {
    const el = e.target;
    if (!shouldUpper(el)) return;
    const v = el.value, u = v.toUpperCase();
    if (v !== u){
      const a = el.selectionStart, b = el.selectionEnd;
      el.value = u;
      try { el.setSelectionRange(a, b); } catch(_){}
    }
  }, true);
  function applyAutoCaps(root = document){
    root.querySelectorAll('input,textarea').forEach(el => {
      if (shouldUpper(el)) el.setAttribute('autocapitalize', 'characters');
    });
  }

  // Date-only formatter (DD-MM-YYYY)
  function formatDateOnly(isoOrStr) {
    if (!isoOrStr) return '';
    const d = new Date(isoOrStr);
    if (isNaN(d)) return String(isoOrStr);
    const dd = pad2(d.getDate());
    const mm = pad2(d.getMonth() + 1);
    const yyyy = d.getFullYear();
    return `${dd}-${mm}-${yyyy}`;
  }

  /* ----------------------------- 6) INIT HEADER ----------------------------- */
  /* Sequential NE-prefixed invoice numbers.
     Tries the backend first (so the whole shop shares one counter);
     falls back to a device-local counter if the backend call fails
     or hasn't been added yet (see server snippet in project notes). */
  const INVOICE_COUNTER_KEY = 'nusrat.invoiceCounter';
  const INVOICE_PAD = 5; // NE00001, NE00002, ...

  function padInvoiceNum(n){ return String(n).padStart(INVOICE_PAD, '0'); }

  function getLocalNextInvoiceNumber(){
    let counter = parseInt(localStorage.getItem(INVOICE_COUNTER_KEY) || '0', 10);
    if (!Number.isFinite(counter)) counter = 0;
    counter += 1;
    try { localStorage.setItem(INVOICE_COUNTER_KEY, String(counter)); } catch(_){}
    return `NE${padInvoiceNum(counter)}`;
  }

  async function fetchNextInvoiceNumberFromServer(){
    const url = `${WEB_APP_URL}?action=getNextInvoiceNumber&token=${encodeURIComponent(AUTH_TOKEN)}`;
    try{
      const res = await fetch(url, { method:'GET' });
      const data = await res.json();
      if (data && data.ok && data.invoiceNumber) return String(data.invoiceNumber);
    }catch(e){
      console.warn('Invoice number: falling back to local counter.', e);
    }
    return null;
  }

  async function initInvoiceNumber(){
    const serverNum = await fetchNextInvoiceNumberFromServer();
    els.invoiceNumber.value = serverNum || getLocalNextInvoiceNumber();
    initializeInvoiceDisplay();
  }

  const today = new Date();
els.invoiceDate.value =
  `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;

  /* ----------------------------- Payment Mode (Emoji Icons) ------------- */
  function initPaymentModeIcons(root = document) {
    const group = root.querySelector('.pm-buttons');
    const hidden = root.getElementById
      ? root.getElementById('paymentMode')
      : root.querySelector('#paymentMode');
    if (!group || !hidden) return;

    const buttons = Array.from(group.querySelectorAll('.pm-btn'));

    function setSelected(btn) {
      buttons.forEach(b => {
        const sel = b === btn;
        b.classList.toggle('selected', sel);
        b.setAttribute('aria-checked', sel ? 'true' : 'false');
        b.tabIndex = sel ? 0 : -1; // roving tabindex
      });
      hidden.value = btn.dataset.value || '';
      // Fire a change so existing listeners (recalc/persist) react
      hidden.dispatchEvent(new Event('change', { bubbles: true }));
    }

    // Click selection
    buttons.forEach(btn => btn.addEventListener('click', () => setSelected(btn)));

    // Keyboard navigation (Arrow keys, Enter/Space)
    group.addEventListener('keydown', (e) => {
      const active = document.activeElement;
      const i = buttons.indexOf(active);
      if (i === -1) return;

      if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
        e.preventDefault();
        const next = buttons[(i + 1) % buttons.length];
        next.focus();
        setSelected(next);
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        const prev = buttons[(i - 1 + buttons.length) % buttons.length];
        prev.focus();
        setSelected(prev);
      } else if (e.key === ' ' || e.key === 'Enter') {
        e.preventDefault();
        setSelected(active);
      }
    });

    // Initialize focusability
    buttons.forEach((b, idx) => (b.tabIndex = idx === 0 ? 0 : -1));
  }
  initPaymentModeIcons();

  /* ----------------------------- 6a) VISIT STATS HELPERS ----------------------------- */
  const preferInlineEl = () => (els.inlineCustomerStats || els.previewCustomerStats || null);

  function showStatsLoading(el){
    if (!el) return;
    el.textContent = 'Checking visit history…';
    el.style.display = 'block';
  }
  function hideStats(el){
    if (!el) return;
    el.textContent = '';
    el.style.display = 'none';
  }
  function setStats(el, stats, phone10){
    if (!el) return;
    if (!/^\d{10}$/.test(phone10)){
      hideStats(el);
      return;
    }
    if (!stats){
      el.textContent = 'New customer';
      el.style.display = 'block';
      return;
    }
    const parts = [`Visits: ${Number(stats.count || 0)}`];
    const lastOnly = formatDateOnly(stats.lastVisit);
    if (lastOnly) parts.push(`Last: ${lastOnly}`);
    if (Number.isFinite(Number(stats.totalSpend))) parts.push(`Spent: ₹${Number(stats.totalSpend).toFixed(2)}`);
    el.textContent = parts.join(' • ');
    el.style.display = 'block';
  }

  /* ----------------------------- 6b) FETCH VISIT STATS (server) ----------------------------- */
  function debounce(fn, ms = 450) {
    let t; return (...args) => { clearTimeout(t); t = setTimeout(()=>fn(...args), ms); };
  }

  async function fetchVisitStatsByPhone(phone10) {
    if (!/^\d{10}$/.test(phone10)) return null;
    const url = `${WEB_APP_URL}?action=getVisitStats&token=${encodeURIComponent(AUTH_TOKEN)}&phone=${encodeURIComponent(phone10)}`;
    try{
      const res = await fetch(url, { method:'GET' });
      const data = await res.json();
      if (!data || !data.ok) return null;
      return {
        phone10: data.phone || phone10,
        name: data.name || '',
        count: Number(data.count || 0),
        totalSpend: Number(data.totalSpent || data.totalSpend || 0),
        lastVisit: data.lastVisit || ''
      };
    }catch(e){
      console.error('Visit stats fetch error:', e);
      return null;
    }
  }

  async function pullAndRenderVisitStats(phone10){
    if (/^\d{10}$/.test(phone10)) showStatsLoading(preferInlineEl());
    else { hideStats(preferInlineEl()); }

    const stats = await fetchVisitStatsByPhone(phone10);

    if (stats && stats.name) upsertCustomerCache(stats.name, phone10);

    setStats(preferInlineEl(), stats, phone10);

    if (els.previewCustomerStats){
      if (!stats){
        els.previewCustomerStats.textContent = '';
        els.previewCustomerStats.dataset.count = '0';
        els.previewCustomerStats.dataset.lastVisit = '';
        els.previewCustomerStats.dataset.totalSpend = '0';
      } else {
        setStats(els.previewCustomerStats, stats, phone10);
        els.previewCustomerStats.dataset.count = String(stats.count || 0);
        els.previewCustomerStats.dataset.lastVisit = formatDateOnly(stats.lastVisit) || '';
        els.previewCustomerStats.dataset.totalSpend = String(stats.totalSpend || 0);
      }
    }
  }

  const fetchVisitStatsDebounced = debounce(pullAndRenderVisitStats, 500);

  /* ----------------------------- 6d) OFFER BANNER (Retail-only spend offers) ----------------------------- */
  // Reads live offer status from the Apps Script getOfferStatus endpoint
  // (backed by the Offers + OfferRedemptions sheet tabs). currentOfferStatus
  // holds the last-fetched result for whichever phone is currently entered,
  // so both the banner and the WhatsApp invoice text can read it without
  // re-fetching.
  let currentOfferStatus = [];
  const offerBannerEl = document.getElementById('offerBanner');

  async function fetchOfferStatus(phone10){
    if (!/^\d{10}$/.test(phone10)) return [];
    const url = `${WEB_APP_URL}?action=getOfferStatus&token=${encodeURIComponent(AUTH_TOKEN)}&phone=${encodeURIComponent(phone10)}&saleType=${encodeURIComponent(els.saleType.value || 'Retail')}`;
    try{
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();
      if (data && data.ok && Array.isArray(data.offers)) return data.offers;
    }catch(e){
      console.warn('Offer status: server unavailable.', e);
    }
    return [];
  }

  async function redeemOffer(phone10, offerID){
    try{
      const form = new FormData();
      form.append('payload', JSON.stringify({
        token: AUTH_TOKEN,
        action: 'redeemOffer',
        phone: phone10,
        offerID: offerID,
        invoiceNumber: els.invoiceNumber.value,
        customerName: els.customerName.value
      }));
      const res = await fetch(WEB_APP_URL, { method: 'POST', body: form });
      let ok = false, data = null;
      try { data = await res.json(); ok = !!(data && data.ok); } catch(_) { ok = res.ok; }
      if (ok) {
        await renderOfferBanner(phone10); // refresh counts immediately
      } else {
        alert('Could not mark redeemed — please try again.');
      }
    }catch(e){
      console.error(e);
      alert('Network error marking redeemed.');
    }
  }

  async function renderOfferBanner(phone10){
    if (!offerBannerEl) return;

    // Retail-only, per shop policy — Wholesale never sees or earns offers.
    if (els.saleType.value !== 'Retail' || !/^\d{10}$/.test(phone10)) {
      offerBannerEl.classList.add('hidden');
      currentOfferStatus = [];
      return;
    }

    currentOfferStatus = await fetchOfferStatus(phone10);

    if (!currentOfferStatus.length) {
      offerBannerEl.classList.add('hidden');
      return;
    }

    // Show whichever offer has an unclaimed reward first; otherwise the
    // first offer with any progress at all.
    const ready = currentOfferStatus.find(o => o.owed > 0);
    const inProgress = currentOfferStatus.find(o => o.spend > 0);

    if (ready) {
      offerBannerEl.className = 'offer-banner tier-ready';
      offerBannerEl.innerHTML = `
        <span class="offer-title">🎁 ${ready.name} — ${ready.owed} unclaimed reward${ready.owed > 1 ? 's' : ''}!</span>
        ₹${Number(ready.spend).toLocaleString('en-IN')} counted this offer period · reward: ${ready.rewardDesc}
        <button type="button" class="redeem-btn" id="offerRedeemBtn">Mark 1 Redeemed</button>
      `;
      offerBannerEl.classList.remove('hidden');
      const btn = document.getElementById('offerRedeemBtn');
      if (btn) btn.addEventListener('click', () => redeemOffer(phone10, ready.offerID));
    } else if (inProgress) {
      offerBannerEl.className = 'offer-banner tier-progress';
      offerBannerEl.innerHTML = `
        <span class="offer-title">🎁 ${inProgress.name}</span>
        ₹${Number(inProgress.spend).toLocaleString('en-IN')} counted · ₹${Number(inProgress.remaining).toLocaleString('en-IN')} more for ${inProgress.rewardDesc}
      `;
      offerBannerEl.classList.remove('hidden');
    } else {
      offerBannerEl.classList.add('hidden');
    }
  }

  const renderOfferBannerDebounced = debounce(renderOfferBanner, 500);

  /* ----------------------------- 6c) CUSTOMER AUTOFILL / AUTOSUGGEST ----------------------------- */
  // Local cache of {name, phone} the app has seen. Powers a custom tap-friendly
  // dropdown (native <datalist> is unreliable on mobile browsers) and autofills
  // the other field once one side is picked or matched.
  const CUSTOMERS_KEY = 'nusrat.customers.v1';
  const CUSTOMERS_CAP = 500; // keep the cache from growing unbounded

  function loadCustomerCache(){
    try{ return JSON.parse(localStorage.getItem(CUSTOMERS_KEY) || '[]'); }catch(_){ return []; }
  }
  function saveCustomerCache(list){
    try{ localStorage.setItem(CUSTOMERS_KEY, JSON.stringify(list.slice(-CUSTOMERS_CAP))); }catch(_){}
  }
  function upsertCustomerCache(name, phone10){
    name = (name || '').trim().toUpperCase();
    if (!name || !/^\d{10}$/.test(phone10)) return;
    const list = loadCustomerCache();
    const idx = list.findIndex(c => c.phone === phone10);
    if (idx >= 0) list[idx].name = name;
    else list.push({ name, phone: phone10 });
    saveCustomerCache(list);
  }
  function findCustomerByPhone(phone10){
    return loadCustomerCache().find(c => c.phone === phone10) || null;
  }
  function findCustomerByName(name){
    const matches = loadCustomerCache().filter(c => c.name.toLowerCase() === (name||'').trim().toLowerCase());
    return matches.length === 1 ? matches[0] : null; // only autofill on an unambiguous match
  }
  function dedupeByPhone(list){
    const seen = new Set(); const out = [];
    list.forEach(c => { if (c.phone && !seen.has(c.phone)) { seen.add(c.phone); out.push(c); } });
    return out;
  }

  // Real-time search against the actual sheet, via the Apps Script
  // searchCustomers endpoint (works from any device, not just this one).
  const SERVER_SEARCH_MIN_CHARS = 3;
  async function fetchCustomerSuggestionsFromServer(q){
    const url = `${WEB_APP_URL}?action=searchCustomers&token=${encodeURIComponent(AUTH_TOKEN)}&q=${encodeURIComponent(q)}`;
    try{
      const res = await fetch(url, { method: 'GET' });
      const data = await res.json();
      if (data && data.ok && Array.isArray(data.customers)) return data.customers;
    }catch(e){
      console.warn('Customer search: server unavailable, using local cache only.', e);
    }
    return [];
  }

  // Local cache gives an instant result while typing; once 3+ characters
  // are entered the sheet is searched too, and results are merged in.
  async function matchCustomersByName(q){
    const needle = q.trim().toLowerCase();
    const local = loadCustomerCache().filter(c => c.name.toLowerCase().includes(needle));
    if (needle.length < SERVER_SEARCH_MIN_CHARS) return local;
    const server = await fetchCustomerSuggestionsFromServer(q.trim());
    server.forEach(c => upsertCustomerCache(c.name, c.phone)); // warm the local cache too
    return dedupeByPhone([...server, ...local]);
  }
  async function matchCustomersByPhone(q){
    const digits = q.replace(/\D/g,'');
    if (!digits) return [];
    const local = loadCustomerCache().filter(c => c.phone.includes(digits));
    if (digits.length < SERVER_SEARCH_MIN_CHARS) return local;
    const server = await fetchCustomerSuggestionsFromServer(digits);
    server.forEach(c => upsertCustomerCache(c.name, c.phone));
    return dedupeByPhone([...server, ...local]);
  }

  /** Generic tap-to-select dropdown wired to one input.
   *  match(query) -> Promise<array of {name, phone}>
   *  renderLine(item) -> {main, sub} strings shown in the row
   *  onPick(item) -> called when a row is tapped
   */
  function wireSuggestDropdown(inputEl, listEl, { match, renderLine, onPick }){
    if (!inputEl || !listEl) return;
    let seq = 0; // guards against a slower, older request overwriting a newer one

    function close(){ listEl.classList.add('hidden'); listEl.innerHTML = ''; }

    function open(items){
      if (!items.length){ close(); return; }
      listEl.innerHTML = items.map((item, i) => {
        const { main, sub } = renderLine(item);
        const escMain = String(main).replace(/"/g,'&quot;');
        const escSub  = String(sub || '').replace(/"/g,'&quot;');
        return `<div class="suggest-item" data-idx="${i}"><span>${escMain}</span>${sub ? `<span class="suggest-sub">${escSub}</span>` : ''}</div>`;
      }).join('');
      listEl.classList.remove('hidden');

      Array.from(listEl.children).forEach((row, i) => {
        // mousedown fires before the input's blur, so the tap registers
        // before the dropdown would otherwise get hidden.
        row.addEventListener('mousedown', (e) => {
          e.preventDefault();
          onPick(items[i]);
          close();
        });
      });
    }

    const runMatch = debounce(async (q) => {
      const mySeq = ++seq;
      const items = await match(q);
      if (mySeq !== seq) return; // a newer keystroke already superseded this
      open(items.slice(0, 8));
    }, 300);

    inputEl.addEventListener('input', () => {
      const q = inputEl.value;
      if (!q || !q.trim()){ seq++; close(); return; }
      runMatch(q);
    });
    inputEl.addEventListener('focus', () => {
      const q = inputEl.value;
      if (q && q.trim()) runMatch(q);
    });
    inputEl.addEventListener('blur', () => {
      // slight delay so a row's mousedown-driven pick still lands first
      setTimeout(close, 120);
    });
  }

  wireSuggestDropdown(
    els.customerName,
    document.getElementById('customerNameSuggestions'),
    {
      match: matchCustomersByName,
      renderLine: (item) => ({ main: item.name, sub: item.phone }),
      onPick: (item) => {
        els.customerName.value = String(item.name || '').toUpperCase();
        els.customerPhone.value = item.phone;
        validatePhone();
        if (/^\d{10}$/.test(item.phone)) {
          showStatsLoading(preferInlineEl());
          fetchVisitStatsDebounced(item.phone);
        }
      }
    }
  );

  wireSuggestDropdown(
    els.customerPhone,
    document.getElementById('customerPhoneSuggestions'),
    {
      match: matchCustomersByPhone,
      renderLine: (item) => ({ main: item.phone, sub: item.name }),
      onPick: (item) => {
        els.customerPhone.value = item.phone;
        els.customerName.value = String(item.name || '').toUpperCase();
        validatePhone();
        showStatsLoading(preferInlineEl());
        fetchVisitStatsDebounced(item.phone);
      }
    }
  );

  // Typing a known name autofills the phone (only if phone is still empty) —
  // separate from the dropdown pick, for an exact unambiguous match.
  els.customerName.addEventListener('input', ()=>{
    const match = findCustomerByName(els.customerName.value);
    if (match && !els.customerPhone.value) {
      els.customerPhone.value = match.phone;
      validatePhone();
    }
  });

  // Phone input (10 digits strict)
  els.customerPhone.addEventListener('input', (e)=>{
    e.target.value = e.target.value.replace(/\D/g,'').slice(0,10);
    validatePhone();

    const phone10 = e.target.value;
    if (/^\d{10}$/.test(phone10)) {
      // Instant local autofill while the server visit-stats call is in flight.
      const cached = findCustomerByPhone(phone10);
      if (cached && !els.customerName.value.trim()) {
        els.customerName.value = String(cached.name || '').toUpperCase();
      }
      showStatsLoading(preferInlineEl());
      fetchVisitStatsDebounced(phone10);
      renderOfferBannerDebounced(phone10);
    } else {
      hideStats(preferInlineEl());
      if (offerBannerEl) offerBannerEl.classList.add('hidden');
    }
  });

  // Cache the pair the moment both fields are validly filled — independent of
  // whether the invoice ever gets saved. This is what makes suggestions show
  // up for repeat customers even before a "Save to Sheet" has succeeded.
  function cacheIfBothValid(){
    const name = els.customerName.value.trim();
    const phone = els.customerPhone.value;
    if (name && /^\d{10}$/.test(phone)) upsertCustomerCache(name, phone);
  }
  els.customerName.addEventListener('blur', cacheIfBothValid);
  els.customerPhone.addEventListener('blur', cacheIfBothValid);

  function validatePhone(){
    const ok = /^\d{10}$/.test(els.customerPhone.value);
    if (els.phoneError) {
      els.phoneError.style.display = ok || els.customerPhone.value.length===0 ? 'none' : 'block';
    }
    return ok;
  }

  // Contact Picker
  if (els.pickContactBtn){
    els.pickContactBtn.addEventListener('click', async ()=>{
      try{
        if (!('contacts' in navigator) || !('select' in navigator.contacts)) {
          alert('Contact picking is not supported on this browser. Try Chrome on Android with HTTPS.');
          return;
        }
        const selected = await navigator.contacts.select(['name','tel'], { multiple:false });
        if (!selected || !selected.length) return;
        const c = selected[0];

        let phones = [];
        if (Array.isArray(c.tel)) phones = c.tel;
        else if (Array.isArray(c.phoneNumbers)) phones = c.phoneNumbers.map(p => p.number || p.value || p);
        else if (c.tel) phones = [c.tel];
        else if (c.phoneNumber) phones = [c.phoneNumber];

        const raw = (phones && phones[0]) ? String(phones[0]) : '';
        const digits = raw.replace(/\D/g,'');
        const last10 = digits.slice(-10);
        if (last10.length === 10) { els.customerPhone.value = last10; validatePhone(); }

        if (c.name) {
          if (Array.isArray(c.name)) els.customerName.value = String(c.name[0] || els.customerName.value).toUpperCase();
          else if (typeof c.name === 'string') els.customerName.value = String(c.name || els.customerName.value).toUpperCase();
        }

        const phone10 = els.customerPhone.value;
        if (/^\d{10}$/.test(phone10)) {
          showStatsLoading(preferInlineEl());
          fetchVisitStatsDebounced(phone10);
        } else {
          hideStats(preferInlineEl());
        }
      }catch(err){
        console.error(err);
        alert('Contact picking was cancelled or failed.');
      }
    });
  }

  /* ----------------------------- 7) ITEMS ----------------------------- */
  const LS='nusrat.vertical.items.v7';
  function compute(obj){ return Math.max(0, obj.qty * obj.rate); }
  function liToObj(li){
    const obj = {
      type: li.querySelector('[data-f="type"]').value || '',
      name: ((li.querySelector('[data-f="name"]').value || '').trim() || (li.querySelector('[data-f="type"]').value || 'Item')).toUpperCase(),
      qty:  toNumber(li.querySelector('[data-f="qty"]').value),
      rate: toNumber(li.querySelector('[data-f="rate"]').value)
    };
    if (obj.name.length > NAME_MAX) obj.name = obj.name.slice(0, NAME_MAX);
    obj.amount = compute(obj);
    return obj;
  }
  function getItems(){ return Array.from(els.itemsList.children).map(liToObj); }
  function updateLi(li){
    const amt = liToObj(li).amount;
    li.querySelector('[data-f="amt"]').textContent = amt.toFixed(2);
  }
  function updateItemNumbers(){
    Array.from(els.itemsList.children).forEach((li, index) => {
      const label = li.querySelector('.item-number');
      if (label) label.textContent = `Item ${index + 1}`;
    });
  }
  function updateNameCounter(nameEl, ccEl){
    if(!nameEl) return;
    const len = nameEl.value.length;
    if (ccEl) ccEl.textContent = `${len}/${NAME_MAX}`;
    if (len === NAME_MAX){ showErrorBelow(nameEl, `Max ${NAME_MAX} characters reached.`); }
    else { hideErrorBelow(nameEl); }
  }
  function attachLi(li){
    const typeEl = li.querySelector('[data-f="type"]');
    const nameEl = li.querySelector('[data-f="name"]');
    const qtyEl  = li.querySelector('[data-f="qty"]');
    const ccEl   = li.querySelector('[data-f="cc"]');

    updateNameCounter(nameEl, ccEl);

    nameEl.addEventListener('input', () => {
      if (nameEl.value.length > NAME_MAX) nameEl.value = nameEl.value.slice(0, NAME_MAX);
      updateNameCounter(nameEl, ccEl); updateLi(li); recalc(); persist();
    });

    li.querySelector('[data-act="minus"]').addEventListener('click', ()=>{
      qtyEl.value = Math.max(1, (parseInt(qtyEl.value||'1',10)-1));
      updateLi(li); recalc(); persist();
    });
    li.querySelector('[data-act="plus"]').addEventListener('click', ()=>{
      qtyEl.value = Math.max(1, (parseInt(qtyEl.value||'1',10)+1));
      updateLi(li); recalc(); persist();
    });

    li.addEventListener('input', (e)=>{
      if (e.target === typeEl){
        if ((!nameEl.value || ITEM_OPTIONS.some(o => o.toUpperCase() === nameEl.value.toUpperCase())) && typeEl.value) {
          nameEl.value = typeEl.value.slice(0, NAME_MAX).toUpperCase();
          updateNameCounter(nameEl, ccEl);
        }
      }
      updateLi(li); recalc(); persist();
    });
    li.addEventListener('change', ()=>{ updateLi(li); recalc(); persist(); });

    li.querySelector('.del').addEventListener('click', ()=>{ li.remove(); updateItemNumbers(); recalc(); persist(); });
  }
  function addItem(obj={type:'',name:'',qty:1,rate:''}, { atTop = true } = {}){
    const safeName = (obj.name || obj.type || '').slice(0, NAME_MAX).toUpperCase().replace(/"/g,'&quot;');
    const li = document.createElement('li'); li.className='item';
    li.innerHTML = `
      <div class="item-header">
        <span class="item-number">Item</span>
        <button type="button" class="btn danger del" title="Remove">Remove</button>
      </div>
      <div class="item-fields">
        <div class="field-row">
          <div class="field-col wide">
            <span class="field-label">TYPE</span>
            <select data-f="type">
              <option value="" disabled ${obj.type?'':'selected'}>Select item</option>
              ${ITEM_OPTIONS.map(x=>`<option value="${x}" ${x===obj.type?'selected':''}>${x}</option>`).join('')}
            </select>
          </div>
          <div class="field-col narrow">
            <span class="field-label">QTY</span>
            <div class="stepper">
              <button type="button" class="sbtn" data-act="minus">−</button>
              <input class="qty" data-f="qty" type="number" min="1" step="1" value="${obj.qty||1}"/>
              <button type="button" class="sbtn" data-act="plus">+</button>
            </div>
          </div>
        </div>
        <div class="field-row">
          <div class="field-col wide">
            <span class="field-label">NAME</span>
            <input class="name" data-f="name" placeholder="Name" maxlength="15" value="${safeName}"/>
            <div class="char-counter" data-f="cc" aria-live="polite">0/15</div>
          </div>
          <div class="field-col narrow">
            <span class="field-label">RATE (₹)</span>
            <input class="rate" data-f="rate" type="number" min="0" step="0.01" inputmode="decimal" placeholder="Rate" value="${obj.rate === '' ? '' : (obj.rate||0)}"/>
          </div>
        </div>
        <div class="amt">₹ <span data-f="amt">0.00</span></div>
      </div>
    `;
    if (atTop && els.itemsList.firstChild) els.itemsList.insertBefore(li, els.itemsList.firstChild);
    else els.itemsList.appendChild(li);
    attachLi(li); applyAutoCaps(li); updateLi(li); updateItemNumbers(); recalc();
  }

  // Quickline parse & actions
  function parseQuickline(s){
    const parts = (s||'').trim().split(/\s+/);
    if(!parts.length) return null;
    let name=[], qty=1, rate='';
    for(let i=parts.length-1;i>=0;i--){
      const t=parts[i];
      if(rate==='' && /^[0-9]+(\.[0-9]+)?$/.test(t)){ rate = parseFloat(t); continue; }
      if(qty===1 && /^[0-9]+$/.test(t)){ qty = parseInt(t,10); continue; }
      name = parts.slice(0, i+1); break;
    }
    if(name.length===0) name = [parts[0]];
    const nm = name.join(' ').slice(0, NAME_MAX).toUpperCase();
    return { name: nm, qty, rate: rate===''?'':rate };
  }
  function addFromQuickline(){
    const parsed = parseQuickline(els.quickline.value);
    if(!parsed || parsed.rate===''){ alert('Use: Item  Qty  Rate. Example: "Shirt 2 300"'); return; }
    let typeMatch = ITEM_OPTIONS.find(x => parsed.name.toLowerCase().includes(x.toLowerCase()));
    addItem({ type:typeMatch||'', name:parsed.name, qty:parsed.qty, rate:parsed.rate }, { atTop: true });
    els.quickline.value=''; persist();
  }
  if (els.quicklineForm){
    els.quicklineForm.addEventListener('submit', (e) => { e.preventDefault(); addFromQuickline(); });
  }
  if (els.quickline){
    els.quickline.addEventListener('keydown', (e) => {
      if ((e.key && e.key.toLowerCase() === 'enter') || e.keyCode === 13) { e.preventDefault(); addFromQuickline(); }
    });
    els.quickline.addEventListener('input', () => {
      if (/\n/.test(els.quickline.value)) { els.quickline.value = els.quickline.value.replace(/\n/g, '').trim(); }
    });
  }
  if (els.fabAdd){
    els.fabAdd.addEventListener('click', () => addItem({}, { atTop: true }));
  }

  // Clear items
  if (els.clearItemsBtn){
    els.clearItemsBtn.addEventListener('click', ()=>{
      if(!confirm('Clear all items?')) return;
      els.itemsList.innerHTML = '';
      try { localStorage.removeItem(LS); } catch(_) {}
      recalc();
    });
  }

  // Persistence
  function persist(){ try{ localStorage.setItem(LS, JSON.stringify(getItems())); }catch(_){} }
  function load(){
    const raw=localStorage.getItem(LS);
    if(!raw){ recalc(); return; }
    try{
      const arr=JSON.parse(raw);
      if(Array.isArray(arr) && arr.length){
        els.itemsList.innerHTML='';
        arr.forEach(it=> addItem({
          type: it.type||'',
          name: (it.name||'').slice(0, NAME_MAX),
          qty: it.qty||1,
          rate: (it.rate===''? '': it.rate)
        }, { atTop: false }));
      }
    }catch(e){}
    recalc();
  }

  /* ----------------------------- 8) TOTALS ----------------------------- */
  function buildItemsBreakdown(items){
    const map = new Map();
    items.forEach(it=>{
      const qty=toNumber(it.qty);
      if(!qty) return;
      const key=(it.name||it.type||'Item').toString().trim();
      map.set(key,(map.get(key)||0)+qty);
    });
    const parts=[]; for (const [name,qty] of map.entries()) parts.push(`${qty}x ${name}`);
    return parts.join(', ');
  }

  function formatPreviewNumber(value){
    const n = toNumber(value);
    if (!Number.isFinite(n)) return '0';
    if (Number.isInteger(n)) return String(n);
    return n.toFixed(2).replace(/\.00$/, '');
  }

  function renderItemsLivePreview(){
    if(!els.itemsPreviewRows || !els.itemsLivePreview) return;
    const items = getItems();
    if(!items.length){
      els.itemsLivePreview.classList.add('hidden');
      els.itemsPreviewRows.innerHTML = '';
      return;
    }
    els.itemsLivePreview.classList.remove('hidden');
    els.itemsPreviewRows.innerHTML = items.map(it => `
      <div class="items-preview-row">
        <span class="item-name">${fit(it.name || it.type || 'Item', 24)}</span>
        <span>${formatPreviewNumber(it.qty)}</span>
        <span>₹${formatPreviewNumber(it.rate)}</span>
        <span class="item-amount">₹${formatPreviewNumber(it.amount)}</span>
      </div>
    `).join('');
  }

  /* ----------------------------- UPI QR (Amount Paid) ----------------------------- */
  var UPI_ID = 'Q002318308@ybl';
  var UPI_PAYEE = 'Nusrat Enterprises';
  var upiQrOpen = false;
  var upiQrLastUrl = '';

  function refreshUpiQr(){
    const btn  = document.getElementById('showUpiQrBtn');
    const card = document.getElementById('upiQrCard');
    const err  = document.getElementById('upiQrError');
    const box  = document.getElementById('upiQrBox');
    if (!btn || !card || !err || !box) return;

    // Button is only available for UPI mode
    const isUpi = els.paymentMode.value === 'UPI';
    btn.style.display = isUpi ? 'block' : 'none';
    if (!isUpi) {
      upiQrOpen = false;
      card.style.display = 'none';
      err.style.display = 'none';
      return;
    }

    btn.textContent = upiQrOpen ? 'Hide UPI QR' : '📱 Show UPI QR';
    if (!upiQrOpen) {
      card.style.display = 'none';
      err.style.display = 'none';
      return;
    }

    // QR amount = Amount Paid
    const paid  = toNumber(els.paidAmount.value);
    const grand = toNumber(els.grandTotal.value);
    if (!(paid > 0) || paid > grand) {
      card.style.display = 'none';
      err.textContent = !(paid > 0)
        ? 'Enter Amount Paid to generate the QR.'
        : 'Paid cannot exceed Grand Total.';
      err.style.display = 'block';
      return;
    }
    err.style.display = 'none';
    card.style.display = 'block';

    const inv = (els.invoiceNumber && els.invoiceNumber.value) ? els.invoiceNumber.value : '';
    const note = ('Invoice ' + inv).trim();
    const url = 'upi://pay?pa=' + encodeURIComponent(UPI_ID)
      + '&pn=' + encodeURIComponent(UPI_PAYEE)
      + '&am=' + paid.toFixed(2)
      + '&cu=INR&tn=' + encodeURIComponent(note);

    document.getElementById('upiQrAmt').textContent = paid.toFixed(2);
    document.getElementById('upiPayLink').href = url;

    if (url === upiQrLastUrl && box.firstChild) return; // nothing changed
    upiQrLastUrl = url;
    box.innerHTML = '';
    try {
      new QRCode(box, { text: url, width: 200, height: 200, correctLevel: QRCode.CorrectLevel.M });
    } catch (e) {
      box.textContent = 'QR could not load. Check internet connection.';
    }
  }

  (function initUpiQrUi(){
    const btn = document.getElementById('showUpiQrBtn');
    const save = document.getElementById('upiSaveQrBtn');
    if (btn) btn.addEventListener('click', () => { upiQrOpen = !upiQrOpen; refreshUpiQr(); });
    if (save) save.addEventListener('click', () => {
      const canvas = document.querySelector('#upiQrBox canvas');
      if (!canvas) return;
      const a = document.createElement('a');
      a.href = canvas.toDataURL('image/png');
      a.download = 'upi-qr-' + toNumber(els.paidAmount.value).toFixed(2) + '.png';
      a.click();
    });
  })();

  function recalc(){
    const items=getItems();
    const countQty = items.reduce((s,i)=> s + toNumber(i.qty), 0);
    const breakdown = buildItemsBreakdown(items);

    const subtotal=items.reduce((s,i)=> s + toNumber(i.amount), 0);

    // ✅ Apply GST only when toggle is ON
    const gstOn = !!(gstToggle && gstToggle.checked);
    const gstRate = gstOn ? toNumber(els.taxRate.value) : 0;

    const flat=toNumber(els.flatDiscount.value);
    const gstAmt=subtotal*(gstRate/100);
    let grand=subtotal+gstAmt-flat; if(grand<0) grand=0;

    els.subtotal.value=subtotal.toFixed(2);
    els.grandTotal.value=grand.toFixed(2);
    els.itemsBreakdown.value = breakdown;
    els.itemsCountQty.value = String(countQty);

    const paid=toNumber(els.paidAmount.value);
    let negotiated = grand - paid; if(negotiated < 0) negotiated = 0;
    els.dueAmount.value = negotiated.toFixed(2);

    // Update displays
    document.getElementById('itemCountDisplay').textContent = `${items.length} item${items.length !== 1 ? "s" : ""} · ${countQty} qty`;
    document.getElementById('subtotalDisplay').textContent = `₹ ${subtotal.toFixed(2)}`;
    document.getElementById('subVal').textContent = subtotal.toFixed(2);
    document.getElementById('gstAmt').textContent = gstAmt.toFixed(2);
    document.getElementById('grandVal').textContent = grand.toFixed(2);
    document.getElementById('dueVal').textContent = negotiated.toFixed(2);

    // Show/hide GST row
    const gstRow = document.getElementById('gstRow');
    if (gstRow) gstRow.classList.toggle('hidden', !gstOn);

    renderItemsLivePreview();
    validatePaid();
    refreshUpiQr();
  }

  // Paid validation input constraints
  if (els.paidAmount){
    els.paidAmount.addEventListener('keydown', (e)=>{
      const blocked = ['e','E','+','-'];
      if (blocked.includes(e.key)) e.preventDefault();
    });
    els.paidAmount.addEventListener('input', (e)=>{
      let v = e.target.value || '';
      v = v.replace(/[^\d.]/g, '');
      const parts = v.split('.');
      if (parts.length > 2) v = parts[0] + '.' + parts.slice(1).join('');
      if (parts.length === 2) { parts[1] = parts[1].slice(0, 2); v = parts[0] + '.' + parts[1]; }
      e.target.value = v;
      recalc(); persist();
    });
  }

  // Paid must be > 0 and <= Grand (global rule).
  function validatePaid(){
    const paid = toNumber(els.paidAmount.value);
    const grand = toNumber(els.grandTotal.value);

    if (els.paidAmount.value === '') {
      els.paidError.style.display='none';
      return false;
    }
    if (paid <= 0) {
      els.paidError.textContent='Paid must be greater than 0.';
      els.paidError.style.display='block';
      return false;
    }
    if (paid > grand) {
      els.paidError.textContent='Paid cannot exceed Grand Total.';
      els.paidError.style.display='block';
      return false;
    }
    els.paidError.style.display='none';
    return true;
  }

  ['taxRate','flatDiscount','paidAmount','paymentMode','saleType'].forEach(id=>{
    const el = document.getElementById(id);
    if(!el) return;
    el.addEventListener('input', ()=>{ recalc(); persist(); });
    el.addEventListener('change', ()=>{ recalc(); persist(); });
  });

  // Validation helpers
  function showErrorBelow(el, msg){
    let e=el.parentElement.querySelector('.error');
    if(!e){ e=document.createElement('div'); e.className='error'; el.parentElement.appendChild(e);}
    e.textContent=msg; e.style.display='block';
  }
  function hideErrorBelow(el){
    const e=el.parentElement.querySelector('.error'); if(e) e.style.display='none';
  }

  // Validation policy
  // ONLY for 'preview' we can ignore Payment Mode and Paid Amount;
  // Phone remains strict for all actions.
  function validateAll(forAction='general'){
    let ok=true;

    const isPreview = (forAction === 'preview'); // ONLY preview is relaxed for payment fields

    // Require name
    if(!els.customerName.value.trim()){
      showErrorBelow(els.customerName,'Customer name is required.');
      ok=false;
    } else {
      hideErrorBelow(els.customerName);
    }

    // Phone: strict for ALL actions
    if(!/^\d{10}$/.test(els.customerPhone.value)){
      els.phoneError.style.display='block';
      ok=false;
    } else {
      els.phoneError.style.display='none';
    }

    // Sale type required for all
    if(!els.saleType.value){
      showErrorBelow(els.saleType,'Select sale type.');
      ok=false;
    } else {
      hideErrorBelow(els.saleType);
    }

    // Items
    const rows = Array.from(els.itemsList.children);
    if(!rows.length){ ok=false; alert('Add at least one item.'); }
    let hasValid=false;
    rows.forEach(li=>{
      const sel = li.querySelector('[data-f="type"]');
      const qty = li.querySelector('[data-f="qty"]');
      const rate= li.querySelector('[data-f="rate"]');
      const name= li.querySelector('[data-f="name"]');
      if(!sel.value){ showErrorBelow(sel,'Select an item.'); ok=false; } else hideErrorBelow(sel);
      if(!qty.value){ showErrorBelow(qty,'Enter quantity.'); ok=false; } else hideErrorBelow(qty);
      if(rate.value===''){ showErrorBelow(rate,'Enter rate.'); ok=false; } else hideErrorBelow(rate);
      if (name.value.length > NAME_MAX){ showErrorBelow(name, `Item name cannot exceed ${NAME_MAX} characters.`); ok=false; }
      else if (name.value.length === NAME_MAX) { showErrorBelow(name, `Max ${NAME_MAX} characters reached.`); }
      else { hideErrorBelow(name); }
      if (sel.value && qty.value && rate.value!=='') hasValid=true;
    });
    if(!hasValid) ok=false;

    // Payment Mode + Paid:
    if (isPreview) {
      hideErrorBelow(els.paymentMode);
      hideErrorBelow(els.paidAmount);
    } else {
      if(!els.paymentMode.value){
        showErrorBelow(els.paymentMode,'Select payment mode.');
        ok=false;
      } else {
        hideErrorBelow(els.paymentMode);
      }
      if(els.paidAmount.value===''){
        showErrorBelow(els.paidAmount,'Enter paid amount (must be > 0).');
        ok=false;
      } else {
        hideErrorBelow(els.paidAmount);
        if(!validatePaid()) ok = false;
      }
    }

    if(!ok && forAction!=='general'){ showToast('Please correct the highlighted fields.', 'error'); }
    return ok;
  }

  /* ----------------------------- 9) PREVIEW ----------------------------- */
  function renderPreview(){
    const items = getItems();

    const rowsHtml = items.map(it => `
      <div style="display:flex;justify-content:space-between;border-bottom:1px solid #f3f4f6;padding:6px 0">
        <div>${it.name}</div>
        <div>Qty ${it.qty} × ₹${toNumber(it.rate).toFixed(2)} = <b>₹${toNumber(it.amount).toFixed(2)}</b></div>
      </div>
    `).join('');

    const subtotal = toNumber(els.subtotal.value);

    // ✅ Respect GST toggle here too
    const gstOn = !!(gstToggle && gstToggle.checked);
    const gstRate = gstOn ? toNumber(els.taxRate.value) : 0;

    const gstAmt = subtotal * (gstRate / 100);
    const flat = toNumber(els.flatDiscount.value);
    const grand = Math.max(0, subtotal + gstAmt - flat);
    const paid = toNumber(els.paidAmount.value);
    const negotiated = toNumber(els.dueAmount.value);

    let totalsHtml = "";
    if (gstRate > 0 && gstAmt > 0)
      totalsHtml += `<tr><td>CGST ${gstRate/2}%</td><td style="text-align:right">₹${(gstAmt/2).toFixed(2)}</td></tr>`;
      totalsHtml += `<tr><td>SGST ${gstRate/2}%</td><td style="text-align:right">₹${(gstAmt/2).toFixed(2)}</td></tr>`;
    if (flat > 0)
      totalsHtml += `<tr><td>Discount</td><td style="text-align:right">-₹${flat.toFixed(2)}</td></tr>`;
    totalsHtml += `<tr><td><b>Grand Total</b></td><td style="text-align:right"><b>₹${grand.toFixed(2)}</b></td></tr>`;
    if (els.paymentMode.value)
      totalsHtml += `<tr><td>Payment Mode</td><td style="text-align:right">${els.paymentMode.value}</td></tr>`;
    if (paid > 0)
      totalsHtml += `<tr><td>Paid</td><td style="text-align:right">₹${paid.toFixed(2)}</td></tr>`;
    if (negotiated > 0)
      totalsHtml += `<tr><td><b>Negotiated</b></td><td style="text-align:right"><b>₹${negotiated.toFixed(2)}</b></td></tr>`;

    // COUPON
    let couponHtml = "";
    if (els.saleType.value === "Retail" && couponIsOn()) {
      const couponValue = couponValueFor(grand);
      if (couponValue > 0) {
        const couponNumber = els.invoiceNumber.value;
        const p2d = n => (n < 10 ? "0" + n : n);
        const dt = new Date(); dt.setMonth(dt.getMonth() + 2);
        const validTill = `${p2d(dt.getDate())}-${p2d(dt.getMonth() + 1)}-${dt.getFullYear()}`;
        couponHtml = `
          <tr>
            <td><b>Coupon (${couponNumber})</b><br><small>Valid till ${validTill}</small></td>
            <td style="text-align:right"><b>₹${couponValue}</b></td>
          </tr>
        `;
      }
    }

    // Visit stats from dataset
    let visitStatsHtml = '';
    if (els.previewCustomerStats) {
      const cnt = Number(els.previewCustomerStats.dataset.count || 0);
      const last = els.previewCustomerStats.dataset.lastVisit || '';
      const spent = Number(els.previewCustomerStats.dataset.totalSpend || 0);
      if (cnt > 0) {
        const bits = [`Visits: ${cnt}`];
        if (last) bits.push(`Last: ${last}`);
        if (Number.isFinite(spent)) bits.push(`Spent: ₹${spent.toFixed(2)}`);
        visitStatsHtml = `<div class="print-meta" style="margin:4px 0 8px 0;color:#4b5563;">${bits.join(' • ')}</div>`;
      } else if (/^\d{10}$/.test(els.customerPhone.value)) {
        visitStatsHtml = `<div class="print-meta" style="margin:4px 0 8px 0;color:#4b5563;">New customer</div>`;
      }
    }

    const dateDisplay = els.invoiceDate.value ? formatDateOnly(els.invoiceDate.value) : '';
    const showGstin = !!(gstOn && GSTIN);

    els.invoicePreview.innerHTML = `
      <div class="print-header">
        <div>
          <div class="print-title">Nusrat Enterprises</div>
          <div class="print-meta">📞 7978830017, 9330066455, 9040366455</div>
          <div class="print-meta">📍Plot No. 53, Goutam Nagar, Bhubaneswar, Odisha — 751014</div>
          ${showGstin ? `<div class="print-meta"><b>GSTIN:</b> ${GSTIN}</div>` : ''}
        </div>

        <div style="text-align:right" class="print-meta">
          <div><b>Invoice #:</b> ${els.invoiceNumber.value}</div>
          <div><b>Date:</b> ${dateDisplay || ''}</div>
          <div><b>Customer:</b> ${els.customerName.value || ''}</div>
        </div>
        
      </div>

      ${visitStatsHtml}

      ${rowsHtml}

      <div style="display:flex;justify-content:flex-end;margin-top:8px">
        <table>
          ${totalsHtml}
          ${couponHtml}
        </table>
      </div>
    `;
  }

  /* ----------------------------- 10) WA SUMMARY ----------------------------- */
  function summaryMonospace() {
    const items = getItems();
    const toAscii = s => String(s || '').replace(/[^\x00-\x7F]/g, '');

    function fmtNoDecimal(n) {
      if (n == null || n === '') return '';
      const num = Number(n);
      if (Number.isNaN(num)) return String(n);
      const raw = Number.isInteger(num) ? String(num) : num.toFixed(2).replace(/\.?0+$/, '');
      return toAscii(raw);
    }
    function padR(s, n){ s = String(s); return s.length >= n ? s.slice(0, n) : s + ' '.repeat(n - s.length); }
    function padL(s, n){ s = String(s); return s.length >= n ? s.slice(-n) : ' '.repeat(n - s.length) + s; }

    // Exactly 30 characters per line, fixed-width fields so "x"/"=" always
    // land in the same column:
    //   Id(2)+"."(1) + Name(13) + " "(1) + Qty(3)+"x"(1) + Rate(3)+"="(1) + Amt(5)
    //   =    3       +   13     +   1    +      4        +      4        +  5    = 30
    // No space between Id and Name on purpose. Values wider than their max
    // digits (Qty>999, Rate>999, Amt>99999) truncate from the left rather
    // than breaking the line width.
    const W = { idxDigits: 2, name: 13, qty: 3, rate: 3, amt: 5 };

    const tableHeader =
      `${padR('#', W.idxDigits + 1)}${padR('Item', W.name)} ${padL('Qty', W.qty)} ${padL('Rs', W.rate)} ${padL('Amt', W.amt)}`;

    const tableRows = items.map((it, i) => {
      const qty = Number(it.qty) || 0;
      const rate = Number(it.rate) || 0;
      const amount = qty * rate;
      const nm = toAscii(it.name || it.type || 'Item').slice(0, W.name);
      const idxPart = padL(String(i + 1), W.idxDigits) + '.';
      return `${idxPart}${padR(nm, W.name)} ${padL(fmtNoDecimal(qty), W.qty)}x${padL(fmtNoDecimal(rate), W.rate)}=${padL(fmtNoDecimal(amount), W.amt)}`;
    });
    // Wrapped in ``` on purpose — ONLY this block needs true monospace so the
    // columns line up. Everything outside it stays normal text so *bold*/
    // _italic_ still render (a ``` block disables all other formatting
    // inside it, but has no effect on text outside its own pair of fences).
    const tableBlock = ['```', tableHeader, ...tableRows, '```'].join('\n');

    const subtotal = Number(els.subtotal.value || 0);
    const gstOn = !!(gstToggle && gstToggle.checked);
    const gstRate = gstOn ? Number(els.taxRate.value || 0) : 0;
    const flat = Number(els.flatDiscount.value || 0);
    const gstAmt = subtotal * (gstRate / 100);
    const grand = Math.max(0, subtotal + gstAmt - flat);
    const paid = Number(els.paidAmount.value || 0);

    // Subtotal only earns its own line when GST or a discount is actually
    // changing the total — otherwise Subtotal === Grand Total and it's noise.
    const showSubtotal = (gstRate > 0 && gstAmt > 0) || flat > 0;

    const totals = [
      ...(showSubtotal ? [`Subtotal: ₹${subtotal.toFixed(2)}`] : []),
      ...(gstRate > 0 && gstAmt > 0 ? [`GST (${gstRate}%): ₹${gstAmt.toFixed(2)}`] : []),
      ...(flat > 0 ? [`Discount: -₹${flat.toFixed(2)}`] : []),
      `*Grand Total: ₹${grand.toFixed(2)}*`,
    ];

    // Payment mode folded into the Paid line, and the whole line bolded.
    const paidLine = paid > 0
      ? `*Paid: ₹${paid.toFixed(2)}${els.paymentMode.value ? `(${els.paymentMode.value})` : ''} ✅*`
      : '';

    // Retail-only return policy note.
    const noReturnLine = els.saleType.value === 'Retail'
      ? '⚠️ No Return. Exchange only.'
      : '';

    // OFFER MESSAGE — Retail only. Credit for this invoice = Paid MINUS
    // Bargain (Grand Total − Paid) — not just excluding the bargained
    // amount, but subtracting it again as a deliberate penalty, so heavy
    // haggling actively costs reward progress rather than merely not
    // helping it. Added on top of net-credit-so-far (from the last
    // renderOfferBanner fetch, itself computed the same way server-side),
    // so crossing the threshold on this very purchase still shows the
    // congratulations line immediately. Clamped at 0 so a single very
    // heavily-bargained invoice can't push total credit negative.
    let offerLine = '';
    if (els.saleType.value === 'Retail' && currentOfferStatus.length) {
      const bargain = Math.max(0, grand - paid);
      const thisInvoiceCredit = paid - bargain;
      const withThisInvoice = currentOfferStatus.map(o => {
        const effectiveCredit = Math.max(0, Number(o.spend) + thisInvoiceCredit);
        const eligibleTiers = o.threshold > 0 ? Math.floor(effectiveCredit / o.threshold) : 0;
        const owed = eligibleTiers - Number(o.redeemed);
        const remaining = o.threshold > 0 ? (o.threshold - (effectiveCredit % o.threshold)) : 0;
        return { ...o, effectiveCredit, owed, remaining };
      });
      const ready = withThisInvoice.find(o => o.owed > 0);
      const inProgress = withThisInvoice.find(o => o.effectiveCredit > 0);
      if (ready) {
        offerLine = `🎉 Congratulations! You're eligible for *${ready.rewardDesc}* — free! Ask in-store to claim.`;
      } else if (inProgress) {
        offerLine = `🎁 Pay ₹${Number(inProgress.remaining).toLocaleString('en-IN')} more this season for *${inProgress.rewardDesc}* free! Offer expires 31 Dec 2026.`;
      }
    }

    // COUPON
    let couponLine = "";
    if (els.saleType.value === "Retail" && couponIsOn()) {
      const cVal = couponValueFor(grand);
      if (cVal > 0) {
        const couponNumber = els.invoiceNumber.value;
        const dt = new Date();
        dt.setMonth(dt.getMonth() + 2);
        const validTill = `${pad2(dt.getDate())}-${pad2(dt.getMonth() + 1)}-${dt.getFullYear()}`;
        couponLine = `Coupon: ${couponNumber} | Value: Rs ${cVal} (Redeem before ${validTill})`;
      }
    }

    const showGstin = !!(gstOn && GSTIN);

    const lines = [
      "*🧾 NUSRAT ENTERPRISES*",
      "_Trusted Since 2001_",
      "📞 7978830017, 9330066455, 9040366455",
      "📍 53, Goutam Nagar, BBSR",
      ...(showGstin ? [`GSTIN: ${GSTIN}`] : []),
      "",
      `Inv: *${els.invoiceNumber.value}* | DT: ${new Date().toLocaleDateString('en-GB')}`,
      `Customer: *${els.customerName.value}*`,
      tableBlock,
      ...totals,
      ...(paidLine ? [paidLine] : []),
      ...(offerLine ? [offerLine] : []),
      `⭐ Rate us: ${LINKS.googleFeedback}`,
      ...(noReturnLine ? [noReturnLine] : []),
      "🙂 Thanks for shopping with us!",
      ...(couponLine ? [couponLine] : [])
    ];

    // No outer ``` wrapper around the whole message on purpose: WhatsApp
    // treats a ``` block as monospace/code and does NOT parse *bold*/
    // _italic_ markers inside it — only the item table above is wrapped.
    return lines.join("\n");
  }


  /* ----------------------------- 11) PDF (monospace) ----------------------------- */
  function buildMonospaceHTML() {
    const items=getItems();
    const COLS = { idx:3, name:24, qty:3, rate:8, amt:10 };
    const lineSep = '-'.repeat(COLS.idx+1+COLS.name+1+COLS.qty+1+COLS.rate+1+COLS.amt);
    const header = [ fit('#',COLS.idx), fit('ITEM',COLS.name), fit('QTY',COLS.qty), fit('RATE',COLS.rate), fit('AMOUNT',COLS.amt) ].join(' ');

    const rows = items.map((it,i)=>{
      const idx=String(i+1).padStart(COLS.idx,' ');
      const nm =fit(it.name,COLS.name);
      const qt =String(toNumber(it.qty)).padStart(COLS.qty,' ');
      const rt =p2(toNumber(it.rate),COLS.rate);
      const am =p2(toNumber(it.amount),COLS.amt);
      return `${idx} ${nm} ${qt} ${rt} ${am}`;
    });

    // Totals (respect GST toggle)
    const subtotal=toNumber(els.subtotal.value);
    const gstOn = !!(gstToggle && gstToggle.checked);
    const gstRate= gstOn ? toNumber(els.taxRate.value) : 0;
    const gstAmt=subtotal*(gstRate/100);
    const flat=toNumber(els.flatDiscount.value);
    const grand=Math.max(0, toNumber(els.grandTotal.value)); // already computed with gstOn
    const paid=toNumber(els.paidAmount.value);

    function kv(k,v){ const key=(k+':').padEnd(13,' '); const val=String(v); return key + val; }

    // COUPON TEXT (Unified rule)
    let couponText = "";
    if (els.saleType.value === "Retail" && couponIsOn()) {
      const cVal = couponValueFor(grand);
      if (cVal > 0) {
        const couponNumber = els.invoiceNumber.value;
        const p2d = n => (n < 10 ? "0" + n : n);
        const dt = new Date();
        dt.setMonth(dt.getMonth() + 2);
        const validTill = `${p2d(dt.getDate())}-${p2d(dt.getMonth() + 1)}-${dt.getFullYear()}`;
        couponText =
          kv("Coupon", couponNumber) + "\n" +
          kv("Value", `₹${cVal}`) + "\n" +
          kv("Valid Till", validTill) + "\n";
      }
    }

    const showGstin = !!(gstOn && GSTIN);
    return `
      <div id="monoBox" style="
        width:${mmToPx(RECEIPT_MM)}px; padding:12px; border:1px solid #e5e7eb; border-radius:8px; background:#fff; color:#111827;
        font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, 'Liberation Mono','Courier New', monospace; font-size:12px; line-height:1.4;">
        <pre style="margin:0; white-space:pre-wrap;">${
          [
            'Nusrat Enterprises',
            '📞 7978830017, 9330066455, 9040366455',
            '📍Plot No. 53, Goutam Nagar, Bhubaneswar, Odisha — 751014',
            ...(showGstin ? [`GSTIN: ${GSTIN}`] : []),
            '',
            `Invoice: ${els.invoiceNumber.value}` + (els.invoiceDate.value ? ` | Date: ${new Date().toLocaleDateString('en-GB')}` : ''),
            els.customerName.value ? `Customer: ${els.customerName.value}` : '',
            '',
            header, lineSep, ...rows, lineSep,
            ...
(gstRate > 0 && gstAmt > 0
  ? [
      kv(`CGST ${gstRate / 2}%`, `₹${(gstAmt / 2).toFixed(2)}`),
      kv(`SGST ${gstRate / 2}%`, `₹${(gstAmt / 2).toFixed(2)}`)
    ]
  : []
),

            ...(flat>0 ? [kv('Discount', `-₹${flat.toFixed(2)}`)] : []),
            kv('Grand Total', `₹${grand.toFixed(2)}`),
            ...(els.paymentMode.value ? [kv('Payment Mode', els.paymentMode.value)] : []),
            ...(paid>0 ? [kv('Paid', `₹${paid.toFixed(2)}`)] : []),
            '',
            couponText,
            'Thank you for shopping with Nusrat Enterprises!'
          ].join('\n')
        }</pre>
        <div style="height:8px"></div>
        <div style="font-size:11px;color:#374151">
          <div style="font-weight:600;margin-bottom:4px">Follow & Feedback:</div>
          <div><a id="gLink" href="${LINKS.googleFeedback}" target="_blank" rel="noopener">Google Feedback: ${LINKS.googleFeedback}</a></div>
          <div><a id="igLink" href="${LINKS.instagram}" target="_blank" rel="noopener">Instagram: ${LINKS.instagram}</a></div>
          <div><a id="waLink" href="${LINKS.waChannel}" target="_blank" rel="noopener">WhatsApp Channel: ${LINKS.waChannel}</a></div>
        </div>
      </div>`;
  }

  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.crossOrigin = 'anonymous';
      script.onload = () => resolve();
      script.onerror = () => reject(new Error(`Failed to load script: ${src}`));
      document.head.appendChild(script);
    });
  }

  async function ensurePdfLibraries() {
    if (typeof html2canvas !== 'function') {
      await loadScript('https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js');
    }
    if (!window.jspdf || typeof window.jspdf.jsPDF !== 'function') {
      await loadScript('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js');
    }
    if (typeof html2canvas !== 'function') {
      throw new Error('html2canvas failed to load.');
    }
    if (!window.jspdf || typeof window.jspdf.jsPDF !== 'function') {
      throw new Error('jsPDF failed to load.');
    }
  }

  async function generatePdf() {
    if (!els.monoRender) {
      throw new Error('Missing monoRender container. Add <div id="monoRender"></div> to the HTML.');
    }
    await ensurePdfLibraries();

    if (typeof html2canvas !== 'function') {
      throw new Error('html2canvas is not loaded.');
    }
    if (!window.jspdf || typeof window.jspdf.jsPDF !== 'function') {
      throw new Error('jsPDF is not loaded.');
    }

    els.monoRender.innerHTML = buildMonospaceHTML();
    await new Promise(r => setTimeout(r, 120));
    const box = els.monoRender.querySelector('#monoBox');
    if (!box) {
      throw new Error('PDF render target #monoBox was not created in monoRender.');
    }
    const ig = els.monoRender.querySelector('#igLink');
    const wa = els.monoRender.querySelector('#waLink');
    const gl = els.monoRender.querySelector('#gLink');

    const canvas = await html2canvas(box, { scale: 2, backgroundColor: '#ffffff', useCORS: true });

    const pageWpt = mmToPt(RECEIPT_MM);
    const margin = 8;
    const targetWidth = pageWpt - margin * 2;
    const ratio = canvas.height / canvas.width;
    const targetHeight = targetWidth * ratio;
    const pageHpt = targetHeight + margin * 2;

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({ unit: 'pt', format: [pageWpt, pageHpt] });

    const x = margin, y = margin, w = targetWidth, h = targetHeight;
    const imgData = canvas.toDataURL('image/png');
    pdf.addImage(imgData, 'PNG', x, y, w, h, undefined, 'FAST');

    const scaleX = w / canvas.width;
    const scaleY = h / canvas.height;
    function addLinkHotspot(el, url) {
      if (!el) return;
      const r = el.getBoundingClientRect();
      const base = box.getBoundingClientRect();
      const dx = r.left - base.left;
      const dy = r.top  - base.top;
      const lx = x + dx * scaleX;
      const ly = y + dy * scaleY;
      const lW = r.width * scaleX;
      const lH = r.height * scaleY;
      try { pdf.link(lx, ly, lW, lH, { url }); } catch(_) {}
    }
    addLinkHotspot(ig, LINKS.instagram);
    addLinkHotspot(wa, LINKS.waChannel);
    addLinkHotspot(gl, LINKS.googleFeedback);

    const cust = (els.customerName.value || 'Customer').replace(/[^\w\s-]+/g,'').trim().replace(/\s+/g,'_');
    const filename = `Invoice_${cust}_${els.invoiceDate.value}.pdf`;
    pdf.save(filename);
  }

  /* ----------------------------- 12) VCF ----------------------------- */
  function sanitizeName(s){ return (s||'').replace(/[\n\r;:,]/g,' ').trim(); }
  function makeVCard(){
    const first = sanitizeName(els.customerName.value || '');
    const last = sanitizeName(els.saleType.value || '');
    const phone10 = (els.customerPhone.value || '').replace(/\D/g,'').slice(-10);
    const msisdn = phone10 ? `+91${phone10}` : '';
    const org = 'Nusrat Enterprises';
    const title = last || '';
    const fn = (first + (last ? (' ' + last) : '')).trim() || 'Customer';
    const lines = [
      'BEGIN:VCARD','VERSION:3.0',
      `N:${last};${first};;;`,`FN:${fn}`,
      ...(title ? [`TITLE:${title}`] : []),
      `ORG:${org}`,
      ...(msisdn ? [`TEL;TYPE=CELL,VOICE:${msisdn}`] : []),
      ...(phone10 ? [`X-WA-ID:91${phone10}`] : []),
      `NOTE:Invoice ${els.invoiceNumber.value || ''}${els.paymentMode.value ? (' | Payment ' + els.paymentMode.value) : ''}`,
      'END:VCARD'
    ];
    return lines.join('\r\n');
  }
  function downloadVcfNow(){
    const vcf = makeVCard();
    const blob = new Blob([vcf], { type: 'text/vcard;charset=utf-8' });
    const a = document.createElement('a');
    const safeName = (els.customerName.value || 'Customer').replace(/[^\w\s-]+/g,'').trim().replace(/\s+/g,'_');
    const safeSale = (els.saleType.value || 'Sale').replace(/[^\w\s-]+/g,'').trim().replace(/\s+/g,'_');
    a.href = URL.createObjectURL(blob);
    a.download = `${safeName}_${safeSale}.vcf`;
    document.body.appendChild(a);
    a.click();
    setTimeout(()=>{ URL.revokeObjectURL(a.href); a.remove(); }, 300);
  }

  /* ----------------------------- 13) GOOGLE SHEET ----------------------------- */
  const DEBUG_POST = false; // set true temporarily to see outgoing payload in console

  function normalizeItemsForServer(rawItems) {
    const arr = Array.isArray(rawItems) ? rawItems : (rawItems ? Object.values(rawItems) : []);
    return arr.map(it => {
      const qty  = Number(it?.qty ?? it?.quantity ?? 0);
      const rate = Number(it?.rate ?? it?.price ?? 0);
      const amount = Number.isFinite(Number(it?.amount)) ? Number(it.amount) : Math.max(0, qty * rate);
      const nm = (it?.name || it?.itemName || it?.type || 'Item');
      return {
        type:   String(it?.type || ''),
        name:   String(nm).slice(0, NAME_MAX),
        qty:    Number.isFinite(qty) ? qty : 0,
        rate:   Number.isFinite(rate) ? rate : 0,
        amount: Number.isFinite(amount) ? amount : 0
      };
    });
  }

  async function collectInvoicePayload() {
    const rawItems = getItems();
    const items = normalizeItemsForServer(rawItems);

    const payload = {
      token: AUTH_TOKEN,
      invoiceNumber: els.invoiceNumber.value || '',
      invoiceDate: els.invoiceDate.value || '',
      customerName: (els.customerName.value || '').toUpperCase(),
      customerPhone: els.customerPhone.value || '',
      itemsBreakdown: els.itemsBreakdown.value || '',
      itemsCountQty: els.itemsCountQty.value || '0',
      subtotal: els.subtotal.value || '0',
      taxRate: els.taxRate.value || '0',
      flatDiscount: els.flatDiscount.value || '0',
      grandTotal: els.grandTotal.value || '0',
      paymentMode: els.paymentMode.value || '',
      paidAmount: els.paidAmount.value || '0',
      dueAmount: els.dueAmount.value || '0',
      saleType: els.saleType.value || '',
      items
    };

    if (DEBUG_POST) {
      console.log('[POST] payload:', JSON.stringify(payload, null, 2));
      console.log('[POST] items: isArray=%s, len=%d', Array.isArray(items), items.length);
    }

    return payload;
  }

  let lastPushError = '';

  async function pushToGoogleSheet(opts = {}) {
    const { alertOnResult = true } = opts;
    lastPushError = '';
    if (!validateAll('push')) { lastPushError = 'Please correct the highlighted fields.'; return false; }

    const payload = await collectInvoicePayload();
    try {
      const form = new FormData();
      form.append('payload', JSON.stringify(payload));

      const res = await fetch(WEB_APP_URL, { method: 'POST', body: form });

      // Read the body once, then try to parse it as JSON.
      const raw = await res.text().catch(() => '');
      let data = null;
      try { data = JSON.parse(raw); } catch (_) {}
      const ok = data ? !!data.ok : res.ok;

      if (!ok) {
        lastPushError = (data && data.error) ? String(data.error).slice(0, 300) : `Server error (${res.status || 'no response'}).`;
        if (alertOnResult) showToast('Failed to save to Google Sheet ❌ ' + lastPushError, 'error', 5000);
      }
      return ok;
    } catch (err) {
      console.error(err);
      lastPushError = 'Network error. Check your internet connection.';
      if (alertOnResult) showToast('Failed to save to Google Sheet ❌ ' + lastPushError, 'error', 5000);
      return false;
    }
  }

  /* ----------------------------- 14) ACTIONS ----------------------------- */
  if (els.previewBtn){
    els.previewBtn.addEventListener('click', async ()=>{
      if (!validateAll('preview')) return;
      els.previewCard.style.display='block';
      if (/^\d{10}$/.test(els.customerPhone.value)) {
        await pullAndRenderVisitStats(els.customerPhone.value);
      } else {
        hideStats(els.previewCustomerStats);
      }
      renderPreview();
    });
  }

  if (els.printBtn){
    els.printBtn.addEventListener('click', async (e)=>{
      e.preventDefault();
      if (!validateAll('print')) return;
      try {
        await generatePdf();
      } catch (err) {
        console.error(err);
        alert('PDF generation failed. ' + (err && err.message ? err.message : 'Please try again.'));
      }
    });
  }

  if (els.saveBtn){
    els.saveBtn.addEventListener('click', async ()=>{
      if (!validateAll('push')) return;
      const normalLabel = els.saveBtn.textContent;
      els.saveBtn.disabled = true;
      els.saveBtn.textContent = '⏳ Saving…';
      try {
        const ok = await pushToGoogleSheet({ alertOnResult: false });
        if (ok) {
          showToast(`Saved to Google Sheet ✅ (${els.invoiceNumber.value})`, 'success');
          if (/^\d{10}$/.test(els.customerPhone.value)) {
            upsertCustomerCache(els.customerName.value, els.customerPhone.value);
            await pullAndRenderVisitStats(els.customerPhone.value);
            if (els.previewCard.style.display !== 'none') renderPreview();
          }
        } else {
          showToast('Failed to save to Google Sheet ❌ ' + (lastPushError || 'Please try again.'), 'error', 5000);
        }
      } catch (err) {
        console.error(err);
        showToast('Unexpected error while saving ❌', 'error', 5000);
      } finally {
        els.saveBtn.disabled = false;
        els.saveBtn.textContent = normalLabel;
      }
    });
  }

  function formatReviewDetails(){
    const items = getItems();
    const subtotal = toNumber(els.subtotal.value);
    const gstOn = !!(gstToggle && gstToggle.checked);
    const gstRate = gstOn ? toNumber(els.taxRate.value) : 0;
    const gstAmt = subtotal * (gstRate / 100);
    const discount = toNumber(els.flatDiscount.value);
    const grand = toNumber(els.grandTotal.value);
    const paid = toNumber(els.paidAmount.value);
    const due = toNumber(els.dueAmount.value);
    const count = items.length;
    const qty = items.reduce((sum, item) => sum + toNumber(item.qty), 0);
    const customer = els.customerName.value.trim() || '—';
    const phone = els.customerPhone.value ? `+91 ${els.customerPhone.value}` : '—';
    const invoiceNo = els.invoiceNumber.value || '—';
    const date = els.invoiceDate.value ? formatDateOnly(els.invoiceDate.value) : '—';
    const saleType = els.saleType.value || '—';
    const paymentMode = els.paymentMode.value || '—';
    const coupon = couponIsOn() ? 'Yes' : 'No';

    let rows = `
      <div><span>Invoice #</span><span>${invoiceNo}</span></div>
      <div><span>Date</span><span>${date}</span></div>
      <div><span>Customer</span><span>${customer}</span></div>
      <div><span>Phone</span><span>${phone}</span></div>
      <div><span>Sale Type</span><span>${saleType}</span></div>
      <div><span>Payment Mode</span><span>${paymentMode}</span></div>
      <div><span>Items</span><span>${count} item${count !== 1 ? 's' : ''} · ${qty} qty</span></div>
    `;

    if (gstOn) {
      rows += `<div><span>GST ${gstRate}%</span><span>₹ ${gstAmt.toFixed(2)}</span></div>`;
    }
    if (discount > 0) {
      rows += `<div><span>Discount</span><span>₹ ${discount.toFixed(2)}</span></div>`;
    }
    if (couponIsOn()) {
      rows += `<div><span>Coupon</span><span>${coupon}</span></div>`;
    }
    rows += `
      <div><span>Grand Total</span><span>₹ ${grand.toFixed(2)}</span></div>
      <div><span>Paid</span><span>₹ ${paid.toFixed(2)}</span></div>
      <div><span>Due</span><span>₹ ${due.toFixed(2)}</span></div>
    `;

    return rows;
  }

  function showReviewModal(){
    if (!els.reviewModal || !els.reviewDetails) return;
    els.reviewDetails.innerHTML = formatReviewDetails();
    els.reviewModal.classList.remove('hidden');
  }

  function hideReviewModal(){
    if (!els.reviewModal) return;
    els.reviewModal.classList.add('hidden');
  }

  if (els.reviewClose){
    els.reviewClose.addEventListener('click', hideReviewModal);
  }
  if (els.reviewUpdateBtn){
    els.reviewUpdateBtn.addEventListener('click', hideReviewModal);
  }

  if (els.reviewProceedBtn){
    // Hard guard against a fast double-tap: both click events can land
    // before the modal visually hides (it has no disabled state of its
    // own), which previously let the invoice — and its offer spend — get
    // saved twice. Checked synchronously as the very first thing in the
    // handler, before any await, so a near-simultaneous second tap is a
    // guaranteed no-op rather than a race.
    let isSubmittingInvoice = false;

    els.reviewProceedBtn.addEventListener('click', async () => {
      if (isSubmittingInvoice) return;
      if (!validateAll('complete')) return;

      isSubmittingInvoice = true;
      els.reviewProceedBtn.disabled = true;
      hideReviewModal();
      setBtnLoading(els.completeBtn, true, 'Processing…', null);

      try {
        // Refresh BEFORE saving — summaryMonospace() below adds this
        // invoice's own Grand Total on top of currentOfferStatus.spend, so
        // spend here must still be the pre-save historical total, not
        // include this invoice a second time.
        if (/^\d{10}$/.test(els.customerPhone.value) && els.saleType.value === 'Retail') {
          await renderOfferBanner(els.customerPhone.value);
        }

        const saved = await pushToGoogleSheet({ alertOnResult: true });
        if (!saved) {
          setBtnLoading(els.completeBtn, false, null, '✓ Complete Invoice');
          return;
        }

        upsertCustomerCache(els.customerName.value, els.customerPhone.value);

        const visitCount = Number(els.previewCustomerStats?.dataset.count || 0);
        const isNewCustomer = visitCount === 0;
        if (isNewCustomer) {
          downloadVcfNow();
        }

        const phone = `91${els.customerPhone.value}`;
        const msg = summaryMonospace();
        const delay = isNewCustomer ? 500 : 250;

        setTimeout(() => {
          window.open(
            `https://wa.me/${phone}?text=${encodeURIComponent(msg)}`,
            '_blank',
            'noopener,noreferrer'
          );
          alert('Invoice completed successfully! ✓');
          setBtnLoading(els.completeBtn, false, null, '✓ Complete Invoice');
        }, delay);
      } catch (err) {
        console.error(err);
        alert('Error processing invoice. Please try again.');
        setBtnLoading(els.completeBtn, false, null, '✓ Complete Invoice');
      } finally {
        isSubmittingInvoice = false;
        els.reviewProceedBtn.disabled = false;
      }
    });
  }

  if (els.completeBtn){
    els.completeBtn.addEventListener('click', async ()=>{
      if (!validateAll('complete')) return;
      showReviewModal();
    });
  }

  if (els.copyBtn){
    els.copyBtn.addEventListener('click', ()=>{
      if (!validateAll('copy')) return;
      const items=getItems(); const lines=[];
      lines.push('Nusrat Enterprises');
      lines.push('📞 7978830017, 9330066455, 9040366455');
      lines.push('📍Plot No. 53, Goutam Nagar, Bhubaneswar, Odisha — 751014');

      // Optional: include GSTIN in copied summary if GST is ON
      const gstOn = !!(gstToggle && gstToggle.checked);
      if (gstOn && GSTIN) lines.push(`GSTIN: ${GSTIN}`);

      lines.push('');
      lines.push(`Invoice: ${els.invoiceNumber.value}`);
      if(els.invoiceDate.value) lines.push(`Date: ${els.invoiceDate.value}`);
      if(els.customerName.value) lines.push(`Customer: ${els.customerName.value}`);
      lines.push(''); lines.push('Items:');
      items.forEach((it,i)=>lines.push(`${i+1}. ${it.name} — Qty ${it.qty} × ₹${toNumber(it.rate).toFixed(2)} = ₹${toNumber(it.amount).toFixed(2)}`));

      const subtotal=toNumber(els.subtotal.value);
      const gstRate=gstOn ? toNumber(els.taxRate.value) : 0;
      const flat=toNumber(els.flatDiscount.value);
      const gstAmt=subtotal*(gstRate/100);
      const grand=toNumber(els.grandTotal.value);
      const paid=toNumber(els.paidAmount.value);
      const negotiated=toNumber(els.dueAmount.value);

      lines.push('');
      if(gstRate>0 && gstAmt>0) lines.push(`GST ${gstRate}%: ₹${gstAmt.toFixed(2)}`);
      if(flat>0) lines.push(`Discount: -₹${flat.toFixed(2)}`);
      lines.push(`Grand Total: ₹${grand.toFixed(2)}`);
      if(els.paymentMode.value) lines.push(`Payment Mode: ${els.paymentMode.value}`);
      if(paid>0) lines.push(`Paid: ₹${paid.toFixed(2)}`);
      if(negotiated>0) lines.push(`Negotiated: ₹${negotiated.toFixed(2)}`);
      lines.push('');
      lines.push('Thank you for shopping with Nusrat Enterprises!');
      lines.push('');
      lines.push('Follow & Feedback:');
      lines.push(`Instagram: ${LINKS.instagram}`);
      lines.push(`WhatsApp Channel: ${LINKS.waChannel}`);
      lines.push(`⭐ Write a Review: ${LINKS.googleFeedback}`);
      navigator.clipboard.writeText(lines.join('\n'))
        .catch(()=>alert('Copy failed (permission denied).'));
    });
  }

  function setWaState(stateClass){
    const btn = els.whatsAppBtn;
    if(!btn) return;
    btn.classList.remove('is-saving','is-downloading','is-sending','is-success');
    btn.removeAttribute('aria-busy');
    if(stateClass){
      btn.classList.add(stateClass);
      if(stateClass !== 'is-success'){ btn.setAttribute('aria-busy','true'); }
    }
  }
  if (els.whatsAppBtn) {
    els.whatsAppBtn.addEventListener('click', async () => {
      if (!validateAll('whatsapp')) return;

      try {
        // Unlike Complete Invoice, this button doesn't save anything, so
        // there's no double-count risk in refreshing here — just make sure
        // currentOfferStatus is actually populated before building the
        // message, rather than relying on whatever the debounced
        // phone-typing fetch last happened to leave it as.
        if (/^\d{10}$/.test(els.customerPhone.value) && els.saleType.value === 'Retail') {
          await renderOfferBanner(els.customerPhone.value);
        }

        const phone = `91${els.customerPhone.value}`;
        const msg = summaryMonospace();
        
        window.open(
          `https://wa.me/${phone}?text=${encodeURIComponent(msg)}`,
          '_blank',
          'noopener,noreferrer'
        );
      } catch (err) {
        console.error(err);
        alert('Error opening WhatsApp. Please try again.');
      }
    });
  }

  if (els.waInvoiceBtn){
    els.waInvoiceBtn.addEventListener('click', ()=>{
      if (!validateAll('whatsappInvoice')) return;
      const phone = `91${els.customerPhone.value}`;
      const msg = summaryMonospace();
      window.open(`https://wa.me/${phone}?text=${encodeURIComponent(msg)}`,'_blank','noopener,noreferrer');

      if (/^\d{10}$/.test(els.customerPhone.value)) {
        pullAndRenderVisitStats(els.customerPhone.value).catch(()=>{});
      }
    });
  }

  /* ----------------------------- 15) TAB & DISPLAY INITIALIZATION ----------------------------- */
  window.setTab = function(tab){
    ['items','customer','payment'].forEach(id=>{
      const section=document.getElementById(id);
      const button=document.getElementById('tab-'+id);
      if(section) section.classList.toggle('hidden', id!==tab);
      if(button) button.classList.toggle('active', id===tab);
    });
  };

  function initializeInvoiceDisplay(){
    const invoiceNumberInput = document.getElementById('invoiceNumber');
    const invoiceDateInput = document.getElementById('invoiceDate');
    const invoiceNumberDisplay = document.getElementById('invoiceNumberDisplay');
    const invoiceDateDisplay = document.getElementById('invoiceDateDisplay');
    
    if (invoiceNumberInput && invoiceNumberDisplay) {
      invoiceNumberDisplay.textContent = `# ${invoiceNumberInput.value}`;
    }
    
    if (invoiceDateInput && invoiceDateDisplay) {
      const dateValue = invoiceDateInput.value;
      if (dateValue) {
        const d = new Date(dateValue);
        invoiceDateDisplay.textContent = d.toLocaleDateString('en-IN', { day: '2-digit', month: 'short', year: 'numeric' });
      }
    }
  }

  // Boot
  applyAutoCaps();
  load();
  setTab('items');
  initializeInvoiceDisplay();
  initInvoiceNumber();
})();
