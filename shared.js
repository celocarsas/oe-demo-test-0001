// Shared config, demo data, relay helpers, Teams helpers and the flow engine
// for the fashion "Outbound orchestration" OE mockups (oe1.html, oe2.html, action.html, carrier.html).
// All names, codes and numbers are INVENTED. Do not put real customer data in this public repo.

// ================= CONFIG (the only lines you normally change) =================
const TEAMS_WEBHOOK = 'https://defaultb7ace95d83d7472385c7b157572080.9d.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/02/workflows/1e4fee1411fd462994dea580f4d67c00/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=alfQdwKQaFTlAmH7wq7kwAbsvK39mR5b0gS2Ypm0p0g';
const RELAY_URL = 'https://ntfy.sh/';

const BRAND = 'Maison A';                       // neutral label for the customer
const PEOPLE = { allocator: 'Marco', outbound: 'Giulia' };

// ================= Dates (relative to today, so the demo works any day) =================
const TODAY = (() => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; })();
function addDays(n) { const d = new Date(TODAY); d.setDate(d.getDate() + n); return d; }
function isoDate(d) { return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function fmtDay(d) { return d.toLocaleDateString('en-GB', { weekday: 'short', day: '2-digit', month: 'short' }); }
function parseIso(s) { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); }

// ================= Demo data =================
const DEMO = {
  // OE 1 · Release pre-delivery notes (prebolle) with carrier proposal
  release: {
    orders: 38, prebolle: 24, pairs: 1860, stores: 14,
    byRegion: [['EMEA', '11 prebolle · 820 pairs'], ['Americas', '8 prebolle · 640 pairs'], ['APAC', '5 prebolle · 400 pairs']],
    standard: 17, proposed: 7,
    proposals: [
      { pb: 'PB-2612-0418', store: 'Dubai Mall', cartons: 6, carrier: 'SkyBridge Cargo', otif: 96, cost: 182 },
      { pb: 'PB-2612-0421', store: 'São Paulo Iguatemi', cartons: 4, carrier: 'BlueRoute Logistics', otif: 93, cost: 240 },
      { pb: 'PB-2612-0425', store: 'Seoul Cheongdam', cartons: 3, carrier: 'SkyBridge Cargo', otif: 95, cost: 156 },
    ],
    saving: 310, otifProposed: 95, otifToday: 88,
  },
  // OE 2 · Invoice, documents for non-integrated carriers, tracking
  ship: {
    packed: 18, pairs: 1240, integrated: 14, nonIntegrated: 4,
    discrepancy: { pb: 'PB-2612-0433', packed: 46, planned: 48 },
    carrier: { name: 'BlueRoute Logistics', email: 'pickup@blueroute.example', id: 'C-0457' },
    backup: { name: 'SkyBridge Cargo', slot: '17:30', extra: 64, otif: 96 },
    shipments: [
      { pb: 'PB-2612-0436', store: 'New York SoHo',          cartons: 5, pairs: 68, tracking: 'BR4471902265' },
      { pb: 'PB-2612-0437', store: 'Miami Design District',  cartons: 4, pairs: 52, tracking: 'BR4471902281' },
      { pb: 'PB-2612-0438', store: 'Los Angeles Melrose',    cartons: 4, pairs: 50, tracking: 'BR4471902290' },
      { pb: 'PB-2612-0439', store: 'Chicago Oak Street',     cartons: 3, pairs: 42, tracking: 'BR4471902304' },
    ],
  },
};
// Default carrier answer used by the on-page fallback: pickup only tomorrow (= too late, demo path)
DEMO.ship.defaultAnswer = { pickupDate: isoDate(addDays(1)), slot: '09:00–12:00' };

// ================= Relay (ntfy.sh) =================
function relayPublish(topic, obj) {
  // no custom headers -> simple CORS request, no preflight
  return fetch(RELAY_URL + encodeURIComponent(topic), { method: 'POST', body: JSON.stringify(obj) });
}
function relaySubscribe(topic, onEvent) {
  const es = new EventSource(RELAY_URL + encodeURIComponent(topic) + '/sse');
  es.onmessage = e => {
    try {
      const d = JSON.parse(e.data);
      if (d.event && d.event !== 'message') return;
      onEvent(JSON.parse(d.message));
    } catch (_) { /* ignore non-JSON */ }
  };
  return es;
}

// ================= Teams =================
function sendCard(card) {
  if (!TEAMS_WEBHOOK.startsWith('https://')) { console.warn('Teams webhook not configured: card not sent'); return Promise.resolve(); }
  return fetch(TEAMS_WEBHOOK, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ type: 'message', attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', contentUrl: null, content: card }] }),
  }).catch(err => console.warn('Teams card failed', err));
}
const tb = (text, o = {}) => ({ type: 'TextBlock', text, wrap: true, ...o });
const head = (kicker, title, color = 'Default') => [
  tb(kicker, { size: 'Small', isSubtle: true, weight: 'Bolder' }),
  tb(title, { size: 'Large', weight: 'Bolder', color, spacing: 'Small' }),
];
const section = t => tb(t, { weight: 'Bolder', size: 'Medium', spacing: 'Large', separator: true });
const facts = arr => ({ type: 'FactSet', facts: arr.map(([title, value]) => ({ title, value })) });
const reco = (main, sub) => ({ type: 'Container', style: 'emphasis', items: [tb(main, { weight: 'Bolder' }), ...(sub ? [tb(sub, { isSubtle: true, spacing: 'Small' })] : [])] });
const card = (body, actions) => ({ $schema: 'http://adaptivecards.io/schemas/adaptive-card.json', type: 'AdaptiveCard', version: '1.4', msteams: { width: 'Full' }, body, actions });

// Links are built from the page address, so the files work in any repo or folder
const pageBase = () => new URL('.', location.href).href;

// ================= Flow engine (draws the OE canvas) =================
const $ = id => document.getElementById(id);
const sleep = ms => new Promise(r => setTimeout(r, ms));

const OE = (() => {
  const I = {
    start:  '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><path d="M12 4v10M8 10l4 4 4-4"/><circle cx="12" cy="19" r="1.6"/></svg>',
    step:   '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linejoin="round"><rect x="3.5" y="4" width="6" height="6" rx="1.2"/><rect x="14.5" y="14" width="6" height="6" rx="1.2"/><path d="M6.5 10v4.5a2 2 0 0 0 2 2h6M17.5 14V9.5a2 2 0 0 0-2-2h-6"/></svg>',
    end:    '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.6"><circle cx="12" cy="12" r="7.5"/><path d="m8.8 12.2 2.2 2.2 4.4-4.6" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    signal: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"><circle cx="12" cy="12" r="2"/><path d="M8.5 8.5a5 5 0 0 0 0 7M15.5 8.5a5 5 0 0 1 0 7M6 6a8.5 8.5 0 0 0 0 12M18 6a8.5 8.5 0 0 1 0 12"/></svg>',
  };
  const HDR = { start: ['Start process', I.start], step: ['Process step', I.step], resume: ['Resume process', I.start], end: ['End process', I.end] };
  const APP = {
    celonis: ['#000', 'Celonis', '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round"><path d="M17 7.5A7 7 0 1 0 17 16.5"/></svg>'],
    stealth: ['#2b2d42', 'Stealth ERP', 'ST'],
    rpa:     ['#e07a1f', 'RPA bot', 'RPA'],
    teams:   ['#7876e8', 'Microsoft Teams', 'T'],
    outlook: ['#0f6cbd', 'Outlook', 'O'],
    forms:   ['#a1d36e', 'Celonis Forms', '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2.4" stroke-linecap="round"><path d="M6 4h12v16H6z"/><path d="M9 9h6M9 13h6M9 17h3"/></svg>'],
    carrier: ['#0e7490', 'Carrier portal / EDI', '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2.2" stroke-linejoin="round"><path d="M3 7h11v9H3zM14 10h4l3 3v3h-7z"/><circle cx="7" cy="17.5" r="1.6" fill="#fff"/><circle cx="17" cy="17.5" r="1.6" fill="#fff"/></svg>'],
    ai:      ['#7c3aed', 'Celonis AI agent', '<svg viewBox="0 0 24 24" fill="#fff"><path d="M12 2l2.2 6.3L20 10l-5.8 1.7L12 18l-2.2-6.3L4 10l5.8-1.7z"/></svg>'],
  };
  const tile = k => { const [bg, title, inner] = APP[k]; const fs = inner.startsWith('<') ? '' : inner.length >= 3 ? 'font-size:7px' : inner.length === 2 ? 'font-size:8px' : ''; return `<span class="oe-tile" style="background:${bg};${fs}" title="${title}">${inner}</span>`; };

  let NODES = [], EDGES = [], B, W0, H0, world, canvas, zVal;
  const view = { s: 1, tx: 0, ty: 0 };

  function renderNode(n) {
    if (n.type === 'split' || n.type === 'merge') {
      const glyph = n.type === 'split' ? '<path d="M20 20 L32 32 M32 20 L20 32"/>' : '<path d="M19 21 L26 30 L33 21 M26 30 V35"/>';
      return `<div class="oe-gw" id="${n.id}" style="left:${n.x}px;top:${n.y}px">
        <svg viewBox="0 0 52 52" width="52" height="52"><path class="d" d="M26 2 50 26 26 50 2 26Z" stroke-width="2"/><g fill="none" stroke-width="2.2" stroke-linecap="round">${glyph}</g></svg>
        <small>${n.t}</small><span class="oe-pill"></span></div>`;
    }
    const [h, icon] = HDR[n.type];
    const lead = n.apps ? `<span class="oe-stack">${n.apps.map(tile).join('')}${n.more ? `<span class="oe-more">+ ${n.more}</span>` : ''}</span>` : `<span class="oe-av">${I.signal}</span>`;
    return `<div class="oe-card" id="${n.id}" style="left:${n.x}px;top:${n.y}px">
      <div class="oe-card__h">${icon}<b>${h}</b><span class="oe-pill"></span><span class="oe-kebab">···</span></div>
      <div class="oe-card__b">${lead}<span class="oe-card__l" title="${(n.d || n.t).replace(/"/g, '&quot;')}">${n.t}</span>${n.form ? '<button class="oe-formlink" id="formLink">✉ Open form</button>' : ''}</div>
    </div>`;
  }

  function apply(anim = false) {
    canvas.classList.toggle('anim', anim);
    world.style.transform = `translate(${view.tx}px, ${view.ty}px) scale(${view.s})`;
    const g = 20 * view.s;
    canvas.style.backgroundSize = `${g}px ${g}px`;
    canvas.style.backgroundPosition = `${view.tx}px ${view.ty}px`;
    zVal.textContent = Math.round(view.s * 100) + '%';
  }
  function home(anim) {
    const W = canvas.clientWidth;
    view.s = Math.max(0.35, Math.min(W / 1150, 0.9)); view.tx = W / 2; view.ty = 24 + 30 * view.s; apply(anim);
  }
  function fitAll(anim = true) {
    const W = canvas.clientWidth, H = canvas.clientHeight;
    view.s = Math.min(W / (W0 + 60), H / (H0 + 60)); view.tx = W / 2 - (B.x0 + W0 / 2) * view.s; view.ty = 20 - B.y0 * view.s; apply(anim);
  }
  function zoomBy(f, cx = canvas.clientWidth / 2, cy = canvas.clientHeight / 2, anim = true) {
    const s = Math.max(0.2, Math.min(1.6, view.s * f));
    view.tx = cx - (cx - view.tx) * (s / view.s); view.ty = cy - (cy - view.ty) * (s / view.s); view.s = s; apply(anim);
  }
  function focusNode(id) {
    const n = NODES.find(n => n.id === id); if (!n) return;
    const w = n.type === 'split' || n.type === 'merge' ? 280 : 400;
    const cx = n.x + w / 2, cy = n.y + 44, W = canvas.clientWidth, H = canvas.clientHeight;
    view.ty = H * 0.45 - cy * view.s;
    const sx = view.tx + cx * view.s;
    if (sx < 210 * view.s || sx > W - 210 * view.s) view.tx = W / 2 - cx * view.s;
    apply(true);
  }

  function init(cfg) {
    NODES = cfg.nodes; EDGES = cfg.edges; B = cfg.bounds;
    W0 = B.x1 - B.x0; H0 = B.y1 - B.y0;
    world = $('world'); canvas = $('canvas'); zVal = $('zVal');
    world.innerHTML =
      `<svg class="oe-svg" style="left:${B.x0}px;top:${B.y0}px;width:${W0}px;height:${H0}px" viewBox="${B.x0} ${B.y0} ${W0} ${H0}">
        <defs>
          <marker id="arG" viewBox="0 0 8 8" refX="7" refY="4" markerWidth="8" markerHeight="8" orient="auto"><path d="M0 0 8 4 0 8z" fill="#b8bccb"/></marker>
          <marker id="arT" viewBox="0 0 8 8" refX="7" refY="4" markerWidth="8" markerHeight="8" orient="auto"><path d="M0 0 8 4 0 8z" fill="#3e9a6c"/></marker>
        </defs>
        ${EDGES.map((e, i) => `<path class="oe-e" id="e${i}" d="${e.d}" marker-end="url(#arG)"/>`).join('')}
      </svg>` +
      NODES.map(renderNode).join('') +
      EDGES.map((e, i) => e.chip ? `<span class="oe-chip" id="c${i}" style="left:${e.cx}px;top:${e.cy}px">${e.chip}</span>` : '').join('');

    $('zIn').onclick = () => zoomBy(1.2);
    $('zOut').onclick = () => zoomBy(1 / 1.2);
    $('zFit').onclick = () => fitAll();
    canvas.addEventListener('wheel', e => {
      e.preventDefault();
      if (e.ctrlKey || e.metaKey) { const r = canvas.getBoundingClientRect(); zoomBy(Math.exp(-e.deltaY / 300), e.clientX - r.left, e.clientY - r.top, false); }
      else { view.tx -= e.deltaX; view.ty -= e.deltaY; apply(false); }
    }, { passive: false });
    let drag = null;
    canvas.addEventListener('mousedown', e => {
      if (e.target.closest('.oe-card, .oe-gw, button')) return;
      drag = { x: e.clientX, y: e.clientY, tx: view.tx, ty: view.ty }; canvas.classList.add('dragging');
    });
    window.addEventListener('mousemove', e => { if (!drag) return; view.tx = drag.tx + e.clientX - drag.x; view.ty = drag.ty + e.clientY - drag.y; apply(false); });
    window.addEventListener('mouseup', () => { drag = null; canvas.classList.remove('dragging'); });
    window.addEventListener('resize', () => home(false));
    home(false);
  }

  function setNode(id, cls) {
    const el = $(id); el.classList.remove('done', 'waiting', 'skipped'); if (cls) el.classList.add(cls);
    const p = el.querySelector('.oe-pill');
    if (p) p.innerHTML = cls === 'done' ? '✓ Success' : cls === 'waiting' ? '<span class="pd"></span>Waiting' : '';
    if (cls === 'done' || cls === 'waiting') {
      EDGES.forEach((e, i) => {
        if (e.to === id && $(e.from).classList.contains('done')) {
          $('e' + i).classList.add('taken'); $('e' + i).setAttribute('marker-end', 'url(#arT)');
          if (e.chip) $('c' + i).classList.add('taken');
        }
      });
      focusNode(id);
    }
  }
  // fade a branch (its nodes and the chip on the edge that leads into it)
  function skipBranch(ids) {
    ids.forEach(id => {
      $(id).classList.add('skipped');
      EDGES.forEach((e, i) => { if (e.to === id && e.chip) $('c' + i).classList.add('skipped'); });
    });
  }
  function reset() {
    NODES.forEach(n => setNode(n.id, null));
    EDGES.forEach((e, i) => { $('e' + i).classList.remove('taken'); $('e' + i).setAttribute('marker-end', 'url(#arG)'); if (e.chip) $('c' + i).classList.remove('taken', 'skipped'); });
    home(true);
  }
  return { init, setNode, skipBranch, reset };
})();

function setPill(text, waiting = false) {
  const pill = $('pill'); pill.className = 'status-pill show' + (waiting ? ' waiting' : ''); $('pillText').textContent = text;
}
function hidePill() { $('pill').className = 'status-pill'; }
