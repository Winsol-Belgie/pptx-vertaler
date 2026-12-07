// ============================================================
// Winsol Presentatievertaler — frontend
// ============================================================
// Al het werk met het PPTX-bestand gebeurt hier, in de browser:
//   1. uitpakken (JSZip), alle alinea's uit de dia's halen;
//   2. enkel de teksten (per alinea, opgesplitst in "runs") naar de Worker;
//   3. vertaalde tekst terugzetten in exact dezelfde runs, taalcode aanpassen;
//   4. opnieuw inpakken in dezelfde volgorde en aanbieden als download.
// Er wordt niets bewaard: het bestand verlaat de browser niet, en de
// vertaling bestaat enkel in het geheugen van dit tabblad.

// URL van de Cloudflare Worker (zie worker.js / README.md).
const API_URL = 'https://pptx-vertaler.gwenn-vanthournout.workers.dev/';

const MAX_FILE_MB = 200;
// Grens op de hoeveelheid tekst per presentatie: dit bepaalt de AI-kost,
// niet de bestandsgrootte (afbeeldingen worden nooit verstuurd).
const MAX_TOTAL_CHARS = 150000;
// Grootte van één aanroep naar de Worker (moet onder de grenzen in worker.js blijven).
const BATCH_MAX_ITEMS = 80;
const BATCH_MAX_CHARS = 8000;
const PARALLEL_CALLS = 4;

const LANGS = {
  nl: { label: 'Nederlands', tag: 'nl-BE', code: 'NL' },
  fr: { label: 'Frans', tag: 'fr-BE', code: 'FR' },
  de: { label: 'Duits', tag: 'de-DE', code: 'DE' },
  en: { label: 'Engels (Brits)', tag: 'en-GB', code: 'EN' },
  es: { label: 'Spaans', tag: 'es-ES', code: 'ES' },
  it: { label: 'Italiaans', tag: 'it-IT', code: 'IT' },
};
// Naam van een taal in de taal van de app.
const langLabel = (code) => t('lang_' + code);
const GLOSSARY_HEADERS = {
  nl: 'Nederlands', fr: 'Frans', de: 'Duits', en: 'Engels', es: 'Spaans', it: 'Italiaans',
};
// Kolomkoppen die we in de woordenlijst-Excel herkennen.
const HEADER_MAP = {
  nederlands: 'nl', dutch: 'nl', nl: 'nl', vlaams: 'nl',
  frans: 'fr', french: 'fr', 'français': 'fr', francais: 'fr', fr: 'fr',
  duits: 'de', german: 'de', deutsch: 'de', de: 'de',
  engels: 'en', english: 'en', en: 'en',
  spaans: 'es', spanish: 'es', 'español': 'es', espanol: 'es', es: 'es',
  italiaans: 'it', italian: 'it', italiano: 'it', italien: 'it', italienisch: 'it', it: 'it',
};

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const PUA_RE = /[-]/gu;
const LETTER_RE = /\p{L}/u;

// ============================================================
// Auth — overgenomen van Feedbackloop
// ============================================================
const TOKEN_KEY = 'pptxvertaler_token';
let authToken = '';
let authRole = '';

function authHeaders() {
  return authToken ? { 'X-Auth-Token': authToken } : {};
}

const $ = (id) => document.getElementById(id);
const loginScreen = $('loginScreen');
const appRoot = $('appRoot');
const loginUsername = $('loginUsername');
const loginPassword = $('loginPassword');
const loginRemember = $('loginRemember');
const loginSubmitBtn = $('loginSubmitBtn');
const loginError = $('loginError');
const topbar = $('topbar');

async function apiRequest(bodyObj) {
  const res = await fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', ...authHeaders() },
    body: JSON.stringify(bodyObj),
  });
  let data = {};
  try {
    data = await res.json();
  } catch {
    // geen (geldige) JSON-body
  }
  return { ok: res.ok, status: res.status, data };
}

function handleAuthFailure(status) {
  if (status === 401 || status === 403) {
    showLogin(status === 401 ? t('sessionExpired') : t('noAccess'));
    return true;
  }
  return false;
}

function showApp(username, role) {
  authRole = role;
  loginScreen.style.display = 'none';
  appRoot.style.display = 'block';
  topbar.hidden = false;
  $('topbarUser').textContent = username;
  $('topbarRole').textContent = role === 'admin' ? t('roleAdmin') : t('roleUser');
  const isAdmin = role === 'admin';
  $('glossaryCard').hidden = !isAdmin;
  $('usersCard').hidden = !isAdmin;
  loadGlossaryInfo();
}

function showLogin(message) {
  authToken = '';
  authRole = '';
  try {
    localStorage.removeItem(TOKEN_KEY);
    sessionStorage.removeItem(TOKEN_KEY);
  } catch {
    // storage geblokkeerd (privénavigatie) — geen probleem
  }
  appRoot.style.display = 'none';
  loginScreen.style.display = 'flex';
  topbar.hidden = true;
  loginPassword.value = '';
  loginError.textContent = message || '';
}

async function doLogin() {
  const username = loginUsername.value.trim();
  const password = loginPassword.value;
  const remember = loginRemember.checked;
  loginError.textContent = '';
  if (!username || !password) {
    loginError.textContent = t('loginMissing');
    return;
  }
  loginSubmitBtn.disabled = true;
  loginSubmitBtn.textContent = t('loggingIn');
  try {
    const { ok, status, data } = await apiRequest({ mode: 'login', username, password, remember });
    if (!ok) {
      loginError.textContent = status === 401 ? t('loginFailed') : status === 429 ? t('tooManyAttempts') : (data.error || t('loginGenericFail'));
      return;
    }
    authToken = data.token;
    try {
      (remember ? localStorage : sessionStorage).setItem(TOKEN_KEY, authToken);
    } catch {
      // storage geblokkeerd — token blijft enkel in het geheugen
    }
    showApp(data.username, data.role);
  } catch {
    loginError.textContent = t('noConnection');
  } finally {
    loginSubmitBtn.disabled = false;
    loginSubmitBtn.textContent = t('loginBtn');
  }
}

loginSubmitBtn.addEventListener('click', doLogin);
loginPassword.addEventListener('keydown', (e) => { if (e.key === 'Enter') doLogin(); });
loginUsername.addEventListener('keydown', (e) => { if (e.key === 'Enter') loginPassword.focus(); });
$('loginPwToggle').addEventListener('click', () => {
  loginPassword.type = loginPassword.type === 'password' ? 'text' : 'password';
});
$('logoutBtn').addEventListener('click', async () => {
  try {
    await apiRequest({ mode: 'logout' });
  } catch {
    // best-effort
  }
  resetTranslation();
  showLogin();
});

async function tryRestoreSession() {
  let token = '';
  try {
    token = localStorage.getItem(TOKEN_KEY) || sessionStorage.getItem(TOKEN_KEY) || '';
  } catch {
    token = '';
  }
  if (!token) {
    showLogin();
    return;
  }
  authToken = token;
  try {
    const { ok, data } = await apiRequest({ mode: 'auth_me' });
    if (ok) showApp(data.username, data.role);
    else showLogin();
  } catch {
    showLogin(t('noConnectionRelogin'));
  }
}

// ============================================================
// UI-hulpjes
// ============================================================

function setStatus(el, msg, kind) {
  el.textContent = msg || '';
  el.className = 'status' + (kind ? ' ' + kind : '');
}

function wireDropzone(zoneId, inputId, onFile) {
  const zone = $(zoneId);
  const input = $(inputId);
  zone.addEventListener('click', () => input.click());
  zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    zone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) onFile(e.dataTransfer.files[0]);
  });
  input.addEventListener('change', (e) => {
    if (e.target.files.length) onFile(e.target.files[0]);
    input.value = '';
  });
}

// Bestandsnaam tonen in de (groene) zone; zonder bestand de uitleg tonen.
function setFileLabel(id, name) {
  const el = $(id);
  const zone = el.closest('.drop-zone');
  if (zone) {
    zone.classList.toggle('has-file', !!name);
    const hint = zone.querySelector('.drop-hint');
    if (hint) hint.hidden = !!name;
  }
  el.hidden = !name;
  el.textContent = name || '';
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// ============================================================
// Taalkeuze + woordenlijst-info
// ============================================================
const sourceLang = $('sourceLang');
const targetLang = $('targetLang');
const providerSel = $('providerSel');
const PROVIDER_KEY = 'pptxvertaler_provider';
function fillProviderSelect() {
  let keep = providerSel.value;
  if (!keep) {
    try { keep = localStorage.getItem(PROVIDER_KEY) || ''; } catch { keep = ''; }
  }
  providerSel.innerHTML = '';
  providerSel.add(new Option(t('modelClaude'), 'claude'));
  providerSel.add(new Option(t('modelGpt'), 'gpt'));
  providerSel.value = keep === 'gpt' ? 'gpt' : 'claude';
}
providerSel.addEventListener('change', () => {
  try { localStorage.setItem(PROVIDER_KEY, providerSel.value); } catch { /* opslag niet beschikbaar */ }
});
function fillLangSelects() {
  const keep = [sourceLang.value || 'nl', targetLang.value || 'en'];
  for (const sel of [sourceLang, targetLang]) {
    sel.innerHTML = '';
    for (const code of Object.keys(LANGS)) sel.add(new Option(langLabel(code), code));
  }
  sourceLang.value = keep[0];
  targetLang.value = keep[1];
}
fillLangSelects();
fillProviderSelect();
let glossaryInfo = null;

async function loadGlossaryInfo() {
  const el = $('glossaryInfo');
  try {
    const { ok, status, data } = await apiRequest({ mode: 'glossary_info' });
    if (handleAuthFailure(status)) return;
    if (!ok) throw new Error(data.error || t('unknownError'));
    glossaryInfo = data;
  } catch (err) {
    glossaryInfo = null;
    setStatus(el, t('glossaryInfoUnavailable', { msg: err.message }), 'err');
    return;
  }
  updateGlossaryInfoText();
  if (authRole === 'admin') updateGlossaryCurrentText();
}

function formatDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  return isNaN(d) ? '' : d.toLocaleDateString(currentUiLang() + '-BE', { day: 'numeric', month: 'long', year: 'numeric' });
}

function updateGlossaryInfoText() {
  const el = $('glossaryInfo');
  if (!glossaryInfo || !glossaryInfo.available) {
    setStatus(el, t('glossaryNone'), 'err');
    return;
  }
  const langs = glossaryInfo.languages || [];
  const missing = [sourceLang.value, targetLang.value].filter((l) => !langs.includes(l));
  if (missing.length) {
    setStatus(el, t('glossaryMissingLang', { langs: missing.map(langLabel).join(' / ') }), 'err');
    return;
  }
  setStatus(el, glossaryInfo.updatedAt
    ? t('glossaryInfoDate', { n: glossaryInfo.terms, date: formatDate(glossaryInfo.updatedAt) })
    : t('glossaryInfo', { n: glossaryInfo.terms }));
}
sourceLang.addEventListener('change', () => { updateGlossaryInfoText(); updateTranslateBtn(); });
targetLang.addEventListener('change', () => { updateGlossaryInfoText(); updateTranslateBtn(); });

// ============================================================
// Stap 1: PPTX inlezen
// ============================================================
let currentFile = null;
let resultBlob = null;
let lastResult = null;
let resultName = '';
let busy = false;

wireDropzone('dropzone', 'fileInput', handlePptxFile);

function handlePptxFile(file) {
  const fileStatus = $('fileStatus');
  resetTranslation();
  currentFile = null;
  setFileLabel('fname', file.name);
  if (!/\.(pptx|idml)$/i.test(file.name)) {
    setStatus(fileStatus, t('onlyPptx'), 'err');
    updateTranslateBtn();
    return;
  }
  if (file.size > MAX_FILE_MB * 1024 * 1024) {
    setStatus(fileStatus, t('fileTooBig', { size: (file.size / 1048576).toFixed(1), max: MAX_FILE_MB }), 'err');
    updateTranslateBtn();
    return;
  }
  currentFile = file;
  // Sprekersnotities bestaan enkel in PowerPoint.
  $('includeNotes').disabled = isIdmlFile(file.name);
  setStatus(fileStatus, t('fileReady', { size: (file.size / 1048576).toFixed(1) }));
  // Taal uit de bestandsnaam afleiden (bv. "..._NL.pptx").
  const m = file.name.match(/[_\- ](NL|FR|DE|EN|ES|IT)(?=[_\- .])/i);
  if (m) {
    const code = m[1].toLowerCase();
    sourceLang.value = code;
    if (targetLang.value === code) targetLang.value = code === 'en' ? 'fr' : 'en';
    updateGlossaryInfoText();
  }
  updateTranslateBtn();
}

function updateTranslateBtn() {
  const btn = $('translateBtn');
  const same = sourceLang.value === targetLang.value;
  btn.disabled = busy || !currentFile || same;
  providerSel.disabled = busy;
  if (same && currentFile) setStatus($('translateStatus'), t('sameLang'), 'err');
  else if (!busy) setStatus($('translateStatus'), '');
}

function resetTranslation() {
  resultBlob = null;
  lastResult = null;
  resultName = '';
  $('resultCard').style.display = 'none';
  $('reportBody').innerHTML = '';
  $('resultStats').innerHTML = '';
  $('progressBar').hidden = true;
  $('progressFill').style.width = '0%';
}

$('newBtn').addEventListener('click', () => {
  resetTranslation();
  currentFile = null;
  setFileLabel('fname', null);
  setStatus($('fileStatus'), '');
  updateTranslateBtn();
});

$('downloadBtn').addEventListener('click', () => {
  if (!resultBlob) return;
  const url = URL.createObjectURL(resultBlob);
  const a = document.createElement('a');
  a.href = url;
  a.download = resultName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
});

// ============================================================
// PPTX-structuur
// ============================================================

function parseXml(str) {
  const doc = new DOMParser().parseFromString(str, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error(t('xmlError'));
  return doc;
}

function serializeXml(doc) {
  let s = new XMLSerializer().serializeToString(doc);
  s = s.replace(/^<\?xml[^>]*\?>\s*/, '');
  return XML_DECL + s;
}

function partNumber(path) {
  const m = path.match(/(\d+)\.xml$/);
  return m ? parseInt(m[1], 10) : 0;
}

function dirOf(path) {
  return path.slice(0, path.lastIndexOf('/') + 1);
}

function resolveTarget(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dirOf(base) + target).split('/');
  const out = [];
  for (const p of parts) {
    if (p === '..') out.pop();
    else if (p !== '.' && p !== '') out.push(p);
  }
  return out.join('/');
}

function relsPathFor(part) {
  return dirOf(part) + '_rels/' + part.slice(part.lastIndexOf('/') + 1) + '.rels';
}

async function readRels(zip, part) {
  const f = zip.file(relsPathFor(part));
  if (!f) return [];
  const doc = parseXml(await f.async('string'));
  return [...doc.getElementsByTagName('Relationship')].map((r) => ({
    id: r.getAttribute('Id'),
    type: r.getAttribute('Type') || '',
    target: r.getAttribute('TargetMode') === 'External' ? null : resolveTarget(part, r.getAttribute('Target') || ''),
  }));
}

// Geeft de dia's in presentatievolgorde terug, plus per dia de onderdelen
// die erbij horen (SmartArt-diagrammen, sprekersnotities).
async function mapSlides(zip) {
  const pres = parseXml(await zip.file('ppt/presentation.xml').async('string'));
  const rels = await readRels(zip, 'ppt/presentation.xml');
  const relById = Object.fromEntries(rels.map((r) => [r.id, r.target]));
  const order = [];
  const ids = pres.getElementsByTagNameNS(NS_P, 'sldId');
  for (const el of ids) {
    const rid = el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    if (relById[rid] && zip.file(relById[rid])) order.push(relById[rid]);
  }
  const slides = [];
  for (let i = 0; i < order.length; i++) {
    const path = order[i];
    const srels = await readRels(zip, path);
    slides.push({
      path,
      number: i + 1,
      diagrams: srels.filter((r) => r.target && /\/diagrams\/(data|drawing)\d+\.xml$/.test(r.target) && zip.file(r.target)).map((r) => r.target),
      notes: (srels.find((r) => r.target && /notesSlide\d+\.xml$/.test(r.target) && zip.file(r.target)) || {}).target || null,
      layout: (srels.find((r) => r.target && /slideLayout\d+\.xml$/.test(r.target)) || {}).target || null,
    });
  }
  return slides;
}

// Alle alinea's (<a:p>) van een onderdeel, optioneel enkel buiten
// placeholders (voor lay-outs/masters: daar is placeholder-tekst nooit
// zichtbaar op de dia's).
function collectParagraphs(doc, onlyNonPlaceholder) {
  let paras = [...doc.getElementsByTagNameNS(NS_A, 'p')];
  if (onlyNonPlaceholder) {
    paras = paras.filter((p) => {
      let el = p.parentNode;
      while (el && !(el.namespaceURI === NS_P && el.localName === 'sp')) el = el.parentNode;
      if (!el) return true;
      return el.getElementsByTagNameNS(NS_P, 'ph').length === 0;
    });
  }
  return paras;
}

// Splitst een alinea op in segmenten: tekst-runs (a:r), velden (a:fld) en
// regeleindes (a:br), in volgorde.
function paragraphSegments(p) {
  const segs = [];
  for (const c of p.childNodes) {
    if (c.nodeType !== 1 || c.namespaceURI !== NS_A) continue;
    if (c.localName === 'r' || c.localName === 'fld') {
      const tEl = c.getElementsByTagNameNS(NS_A, 't')[0] || null;
      segs.push({
        kind: c.localName,
        text: tEl ? tEl.textContent : '',
        get: () => (tEl ? tEl.textContent : ''),
        set: tEl ? (v) => { tEl.textContent = v; } : null,
      });
    } else if (c.localName === 'br') {
      segs.push({ kind: 'br', text: '\n', get: () => '\n', set: null });
    }
  }
  return segs;
}

function isFixedSegment(seg) {
  // Wordt nooit vertaald: regeleindes, velden (dianummer, datum) en
  // segmenten zonder letters (spaties, tabs, symbolen, cijfers).
  return seg.kind !== 'r' || !LETTER_RE.test(seg.text);
}

// ============================================================
// Gemeenschappelijk
// ============================================================

function isIdmlFile(name) {
  return /\.idml$/i.test(name || '');
}

// Wat de AI niet hoeft te zien: zachte afbreekstreepjes (U+00AD) staan op een
// plek die na vertaling toch niet meer klopt.
function cleanForAi(text) {
  return text.replace(/­/g, '');
}

// Plaatsaanduiding voor het rapport: "dia 5", "p. 4–5", "basispagina"…
function locLabel(loc) {
  if (!loc) return '';
  if (loc.type === 'slide') return t('slideN', { n: loc.n });
  if (loc.type === 'page') return t('pageN', { n: loc.n });
  if (loc.type === 'master') return t('masterLbl');
  if (loc.type === 'unplaced') return t('unplacedLbl');
  return t('layoutLbl');
}

// ============================================================
// PowerPoint (.pptx)
// ============================================================

async function collectPptx(zip, includeNotes) {
  if (!zip.file('ppt/presentation.xml')) throw new Error(t('invalidPptx'));
  const slides = await mapSlides(zip);
  const parts = []; // {path, loc, order, kind, nonPh}
  const seen = new Set();
  const addPart = (path, loc, order, kind, nonPh) => {
    if (!path || seen.has(path) || !zip.file(path)) return;
    seen.add(path);
    parts.push({ path, loc, order, kind, nonPh });
  };
  for (const s of slides) {
    const loc = { type: 'slide', n: s.number };
    addPart(s.path, loc, s.number, 'slide', false);
    for (const d of s.diagrams) addPart(d, loc, s.number, 'diagram', false);
    if (includeNotes && s.notes) addPart(s.notes, loc, s.number, 'notes', false);
  }
  // Zichtbare (niet-placeholder) tekst in de gebruikte lay-outs/masters.
  const layouts = [...new Set(slides.map((s) => s.layout).filter(Boolean))];
  for (const l of layouts) addPart(l, { type: 'layout' }, 9999, 'layout', true);
  for (const l of layouts) {
    const lrels = await readRels(zip, l);
    const master = lrels.find((r) => r.target && /slideMaster\d+\.xml$/.test(r.target));
    if (master) addPart(master.target, { type: 'layout' }, 9999, 'master', true);
  }

  const docs = new Map(); // path -> {doc, part, changed}
  const paragraphs = [];
  for (const part of parts) {
    const doc = parseXml(await zip.file(part.path).async('string'));
    docs.set(part.path, { doc, part, changed: false });
    for (const p of collectParagraphs(doc, part.nonPh)) {
      paragraphs.push({ segs: paragraphSegments(p), path: part.path, loc: part.loc, order: part.order });
    }
  }
  return { format: 'pptx', docs, paragraphs, unitCount: slides.length };
}

// ============================================================
// InDesign (.idml)
// ============================================================
// Een IDML is een zip met XML-bestanden. De tekst staat per "verhaal"
// (doorlopende tekst over één of meer kaders) in Stories/Story_*.xml:
//   <ParagraphStyleRange>            alineastijl
//     <CharacterStyleRange>          tekenstijl (vet, kleur…) = één "run"
//       <Content>tekst</Content>
//       <Br/>                        einde van de alinea
// Tabelcellen en voetnoten zijn eigen alinea's binnen het verhaal.
// Notities (<Note>) en verwijderde tekst bij wijzigingen bijhouden worden
// niet vertaald.

const NS_IDPKG = 'http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging';
const IDML_SKIP = new Set(['Note', 'Properties', 'StoryPreference', 'InCopyExportOption']);
const IDML_NESTED = new Set(['Cell', 'Footnote']);

function idmlSrcList(designmap, tag) {
  return [...designmap.getElementsByTagNameNS(NS_IDPKG, tag)].map((e) => e.getAttribute('src')).filter(Boolean);
}

async function collectIdml(zip) {
  if (!zip.file('designmap.xml')) throw new Error(t('invalidIdml'));
  const designmap = parseXml(await zip.file('designmap.xml').async('string'));
  const storyPaths = idmlSrcList(designmap, 'Story').filter((p) => zip.file(p));
  const spreadPaths = idmlSrcList(designmap, 'Spread').filter((p) => zip.file(p));
  const masterPaths = idmlSrcList(designmap, 'MasterSpread').filter((p) => zip.file(p));
  const languages = [...designmap.getElementsByTagName('Language')].map((l) => ({
    name: l.getAttribute('Name') || '',
    primary: l.getAttribute('PrimaryLanguageName') || '',
  }));

  // Waar staat elk verhaal? (voor het rapport en de volgorde)
  const storyLoc = new Map(); // storyId -> {loc, order}
  let pageCount = 0;
  for (let i = 0; i < spreadPaths.length; i++) {
    const sd = parseXml(await zip.file(spreadPaths[i]).async('string'));
    const names = [...sd.getElementsByTagName('Page')].map((p) => p.getAttribute('Name') || '');
    pageCount += names.length;
    const label = names.length > 1 ? `${names[0]}–${names[names.length - 1]}` : (names[0] || String(i + 1));
    for (const tf of sd.getElementsByTagName('TextFrame')) {
      const id = tf.getAttribute('ParentStory');
      if (id && !storyLoc.has(id)) storyLoc.set(id, { loc: { type: 'page', n: label }, order: i });
    }
  }
  for (const mp of masterPaths) {
    const md = parseXml(await zip.file(mp).async('string'));
    for (const tf of md.getElementsByTagName('TextFrame')) {
      const id = tf.getAttribute('ParentStory');
      if (id && !storyLoc.has(id)) storyLoc.set(id, { loc: { type: 'master' }, order: 8000 });
    }
  }

  const docs = new Map();
  const stories = []; // {path, doc, id}
  for (const path of storyPaths) {
    const doc = parseXml(await zip.file(path).async('string'));
    const storyEl = doc.getElementsByTagName('Story')[0];
    const id = storyEl ? storyEl.getAttribute('Self') : path;
    docs.set(path, { doc, part: { path, kind: 'story' }, changed: false });
    stories.push({ path, doc, id, storyEl });
  }
  // Verankerde kaders (een kader in de tekst van een ander verhaal) krijgen
  // de plaats van dat verhaal.
  for (let pass = 0; pass < 3; pass++) {
    for (const s of stories) {
      const own = storyLoc.get(s.id);
      if (!own) continue;
      for (const tf of s.doc.getElementsByTagName('TextFrame')) {
        const id = tf.getAttribute('ParentStory');
        if (id && !storyLoc.has(id)) storyLoc.set(id, own);
      }
    }
  }

  const paragraphs = [];
  stories.forEach((s, idx) => {
    if (!s.storyEl) return;
    const where = storyLoc.get(s.id) || { loc: { type: 'unplaced' }, order: 9000 };
    const order = where.order * 1000 + idx;
    for (const segs of idmlParagraphs(s.storyEl)) {
      paragraphs.push({ segs, path: s.path, loc: where.loc, order });
    }
  });

  // Stijlen: nodig om de taal (woordafbreking, spelling) aan te passen.
  if (zip.file('Resources/Styles.xml')) {
    const doc = parseXml(await zip.file('Resources/Styles.xml').async('string'));
    docs.set('Resources/Styles.xml', { doc, part: { path: 'Resources/Styles.xml', kind: 'styles' }, changed: false });
  }

  return { format: 'idml', docs, paragraphs, unitCount: pageCount, languages };
}

// Alinea's van één verhaal: lijsten van segmenten (tekstknopen in <Content>).
function idmlParagraphs(root) {
  const result = [];
  const walk = (node, ctx) => {
    for (const c of node.childNodes) {
      if (c.nodeType !== 1) continue;
      const name = c.localName;
      if (IDML_SKIP.has(name)) continue;
      if (name === 'Change' && c.getAttribute('ChangeType') === 'DeletedText') continue;
      if (name === 'Br') {
        if (ctx.segs.length) result.push(ctx.segs);
        ctx.segs = [];
        continue;
      }
      if (name === 'Content') {
        for (const n of c.childNodes) {
          if (n.nodeType === 3) {
            ctx.segs.push({ kind: 'r', text: n.nodeValue, get: () => n.nodeValue, set: (v) => { n.nodeValue = v; } });
          } else {
            // Speciale tekens van InDesign (verwerkingsinstructies) blijven staan.
            ctx.segs.push({ kind: 'pi', text: '', get: () => '', set: null });
          }
        }
        continue;
      }
      if (IDML_NESTED.has(name)) {
        const inner = { segs: [] };
        walk(c, inner);
        if (inner.segs.length) result.push(inner.segs);
        continue;
      }
      walk(c, ctx);
    }
  };
  const ctx = { segs: [] };
  walk(root, ctx);
  if (ctx.segs.length) result.push(ctx.segs);
  return result;
}

// Taal van alinea- en tekenstijlen (en lokale opmaak) omzetten van de bron-
// naar de doeltaal, met een taalnaam die in het document zelf voorkomt.
const IDML_LANG_SRC = {
  nl: /Dutch|\/nl_/i, fr: /French|\/fr_/i, de: /German|\/de_/i,
  en: /English|\/en_/i, es: /Spanish|\/es_/i, it: /Italian|\/it_/i,
};
const IDML_LANG_PREF = {
  nl: [/nl_NL_2005/i, /Dutch: 2005/i, /^\$ID\/Dutch$/i, /nl_NL/i, /Dutch/i],
  fr: [/^\$ID\/French$/i, /fr_FR/i, /^\$ID\/French(?!: Canadian)/i],
  de: [/de_DE_2006/i, /German: 2006/i, /German: Reformed/i, /de_DE/i, /^\$ID\/German(?!: Swiss)/i],
  en: [/English: UK/i, /en_GB/i, /English/i],
  es: [/Spanish: Castilian/i, /es_ES/i, /Spanish/i],
  it: [/^\$ID\/Italian$/i, /it_IT/i, /Italian/i],
};

function setIdmlLanguage(source, src, tgt) {
  let target = null;
  for (const re of IDML_LANG_PREF[tgt]) {
    const hit = source.languages.find((l) => re.test(l.name));
    if (hit) { target = hit.name; break; }
  }
  if (!target) return { ok: false, changed: 0 };
  let changed = 0;
  for (const entry of source.docs.values()) {
    for (const el of entry.doc.getElementsByTagName('*')) {
      const v = el.getAttribute('AppliedLanguage');
      if (v && v !== target && IDML_LANG_SRC[src].test(v)) {
        el.setAttribute('AppliedLanguage', target);
        entry.changed = true;
        changed++;
      }
    }
  }
  return { ok: true, changed, target };
}

// ============================================================
// Stap 3: vertalen
// ============================================================

$('translateBtn').addEventListener('click', runTranslation);

function setProgress(done, total) {
  $('progressBar').hidden = false;
  $('progressFill').style.width = total ? Math.round((done / total) * 100) + '%' : '0%';
}

// Grote bestanden (afbeeldingen, video) zitten bijna altijd in onderdelen die
// we niet aanpassen. JSZip neemt zo'n onderdeel bij het inpakken ongewijzigd
// over, maar enkel als de compressiemethode overeenkomt met die van het
// origineel; anders wordt alles opnieuw gecomprimeerd (traag, veel geheugen).
// Daarom leggen we per onderdeel de oorspronkelijke methode vast. Aangepaste
// XML-onderdelen worden daarna met zip.file() vervangen en gewoon gecomprimeerd.
const MEDIA_EXT_RE = /\.(jpe?g|png|gif|webp|heic|mp4|m4v|mov|avi|wmv|mp3|m4a|wav|zip|pdf)$/i;
function preserveZipCompression(zip) {
  zip.forEach((path, entry) => {
    if (entry.dir) return;
    let method = null;
    try {
      const magic = entry._data && entry._data.compression && entry._data.compression.magic;
      if (magic === '\x00\x00') method = 'STORE';
      else if (magic === '\x08\x00') method = 'DEFLATE';
    } catch {
      method = null;
    }
    // Interne structuur van JSZip niet beschikbaar: al gecomprimeerde media toch niet opnieuw comprimeren.
    if (!method && MEDIA_EXT_RE.test(path)) method = 'STORE';
    if (method) entry.options.compression = method;
  });
}

// Geheugenfout (tabblad zonder werkgeheugen) herkennen voor een duidelijke melding.
// Zip opbouwen als lijst stukken en daar rechtstreeks een Blob van maken.
// zip.generateAsync({type:'blob'}) plakt eerst alle stukken aan elkaar tot
// één grote array en kopieert die nog eens: bij grote bestanden meerdere keren
// de bestandsgrootte aan extra geheugen.
async function zipToBlob(zip, mimeType, onPercent) {
  const chunks = [];
  await new Promise((resolve, reject) => {
    zip.generateInternalStream({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } })
      .on('data', (chunk, meta) => {
        chunks.push(chunk);
        onPercent(Math.floor((meta && meta.percent) || 0));
      })
      .on('error', reject)
      .on('end', resolve)
      .resume();
  });
  return new Blob(chunks, { type: mimeType });
}

function isMemoryError(err) {
  return err instanceof RangeError || /memory|allocation|buffer/i.test(String((err && err.message) || err));
}

async function runTranslation() {
  if (!currentFile || busy) return;
  const src = sourceLang.value;
  const tgt = targetLang.value;
  const includeNotes = $('includeNotes').checked;
  const provider = providerSel.value === 'gpt' ? 'gpt' : 'claude';
  let usedModel = '';
  const status = $('translateStatus');
  busy = true;
  updateTranslateBtn();
  resetTranslation();
  setProgress(0, 1);

  try {
    // --- 1. Uitpakken en alinea's verzamelen ---
    setStatus(status, t('unpacking'));
    const isIdml = isIdmlFile(currentFile.name);
    const zip = await JSZip.loadAsync(currentFile);
    preserveZipCompression(zip);
    const source = isIdml ? await collectIdml(zip) : await collectPptx(zip, includeNotes);
    const { docs, paragraphs } = source;

    const unique = new Map(); // key -> {id, texts, fixed, sendTexts, occurrences:[{segs, path}], loc, order}
    let totalChars = 0;
    let paraCount = 0;
    for (const para of paragraphs) {
      const segs = para.segs;
      if (!segs.some((x) => !isFixedSegment(x))) continue;
      const texts = segs.map((x) => x.text);
      const key = JSON.stringify(texts);
      paraCount++;
      if (!unique.has(key)) {
        unique.set(key, {
          id: String(unique.size + 1),
          texts,
          fixed: segs.map(isFixedSegment),
          sendTexts: encodeSymbols(texts.map(cleanForAi)),
          occurrences: [],
          loc: para.loc,
          order: para.order,
        });
        totalChars += texts.join('').length;
      }
      unique.get(key).occurrences.push({ segs, path: para.path });
    }

    if (!unique.size) throw new Error(t('noText'));
    if (totalChars > MAX_TOTAL_CHARS) {
      throw new Error(t('tooMuchText', { n: totalChars.toLocaleString('nl-BE'), max: MAX_TOTAL_CHARS.toLocaleString('nl-BE') }));
    }

    // --- 2. In delen naar de Worker sturen ---
    const items = [...unique.values()].sort((a, b) => a.order - b.order);
    const batches = makeBatches(items);
    setStatus(status, t('batchesDone', { done: 0, total: batches.length }));
    const results = new Map(); // id -> segs
    const usage = { inputTokens: 0, outputTokens: 0 };
    const glossaryTerms = new Map(); // src -> tgt
    let done = 0;

    let failedBatches = 0;
    let lastBatchError = null;
    const runBatch = async (batch) => {
      let r;
      try {
        r = await translateBatch(batch, src, tgt, provider);
      } catch (err) {
        if (err.authFailure) throw err;
        // Deze alinea's komen hieronder nog eens aan bod (tweede kans).
        failedBatches++;
        lastBatchError = err;
        done++;
        setProgress(done, batches.length);
        return;
      }
      for (const t of r.translations) results.set(String(t.id), t.segs);
      if (r.model) usedModel = r.model;
      usage.inputTokens += r.usage.inputTokens || 0;
      usage.outputTokens += r.usage.outputTokens || 0;
      for (const g of r.glossaryTerms || []) glossaryTerms.set(g.src, g.tgt);
      done++;
      setProgress(done, batches.length);
      setStatus(status, t('batchesDone', { done, total: batches.length }));
    };
    await runPool(batches, runBatch, PARALLEL_CALLS);
    if (failedBatches === batches.length) throw lastBatchError || new Error(t('translateFailed'));

    // Items met een ontbrekende of foute vertaling (verkeerd aantal
    // segmenten) krijgen één tweede kans, in kleine delen.
    const retry = items.filter((it) => !validTranslation(it, results.get(it.id)));
    if (retry.length) {
      setStatus(status, t('retrying', { n: retry.length }));
      const rb = makeBatches(retry, 15);
      await runPool(rb, async (batch) => {
        try {
          const r = await translateBatch(batch, src, tgt, provider);
          if (r.model) usedModel = r.model;
          for (const t of r.translations) {
            const it = batch.find((b) => b.id === String(t.id));
            if (it && validTranslation(it, t.segs)) results.set(it.id, t.segs);
            else if (it && !results.has(it.id)) results.set(it.id, t.segs);
          }
          usage.inputTokens += r.usage.inputTokens || 0;
          usage.outputTokens += r.usage.outputTokens || 0;
        } catch (err) {
          if (err.authFailure) throw err;
          // tweede poging mislukt: deze alinea's blijven onvertaald (zie rapport)
        }
      }, PARALLEL_CALLS);
    }

    // --- 3. Terugzetten ---
    setStatus(status, t('writingBack'));
    const report = { simplified: [], untranslated: [], longer: [], symbols: [] };
    const tgtTag = LANGS[tgt].tag;

    for (const it of items) {
      const out = finalizeSegments(it, results.get(it.id), report);
      if (!out) continue;
      for (const occ of it.occurrences) {
        occ.segs.forEach((seg, i) => {
          if (seg.kind === 'r' && seg.set && seg.get() !== out[i]) {
            seg.set(out[i]);
            docs.get(occ.path).changed = true;
          }
        });
      }
      const before = it.texts.join('');
      const after = out.join('');
      if (after.length > before.length * 1.15 && after.length - before.length >= 8) {
        report.longer.push({ loc: it.loc, before, after });
      }
    }

    // Taalcode van de tekst aanpassen (spellingcontrole en woordafbreking).
    if (isIdml) {
      report.idmlLanguage = setIdmlLanguage(source, src, tgt);
    } else {
      for (const { doc, part } of docs.values()) {
        if (part.kind === 'layout' || part.kind === 'master') continue;
        if (setLanguage(doc, src, tgtTag)) docs.get(part.path).changed = true;
      }
    }

    // --- 4. Opnieuw inpakken (zelfde volgorde, enkel gewijzigde onderdelen) ---
    setStatus(status, t('packing'));
    for (const [path, entry] of docs) {
      if (entry.changed) zip.file(path, serializeXml(entry.doc), { createFolders: false });
    }
    if (isIdml && zip.file('mimetype')) {
      // IDML-eis: "mimetype" blijft het eerste bestand en wordt niet gecomprimeerd.
      zip.file('mimetype', await zip.file('mimetype').async('string'), { compression: 'STORE', createFolders: false });
    }
    let lastPackPct = -1;
    resultBlob = await zipToBlob(zip, isIdml
      ? 'application/vnd.adobe.indesign-idml-package'
      : 'application/vnd.openxmlformats-officedocument.presentationml.presentation', (pct) => {
      // Voortgang tonen: bij grote bestanden duurt het inpakken even.
      if (pct !== lastPackPct) {
        lastPackPct = pct;
        setStatus(status, t('packing') + ' ' + pct + '%');
        setProgress(pct, 100);
      }
    });
    resultName = outputName(currentFile.name, src, tgt);

    // --- 5. Rapport ---
    const glossaryCheck = checkGlossary(items, results, glossaryTerms, report);
    lastResult = { fileName: currentFile.name, format: isIdml ? 'idml' : 'pptx', unitCount: source.unitCount, paraCount, usage, report, glossaryCheck, src, tgt, includeNotes, provider, model: usedModel };
    renderResult(lastResult, true);
    setStatus(status, t('done'), 'ok');
  } catch (err) {
    if (!err.authFailure) setStatus(status, isMemoryError(err) ? t('outOfMemory') : (err.message || String(err)), 'err');
    $('progressBar').hidden = true;
  } finally {
    busy = false;
    updateTranslateBtn();
    if (resultBlob) setStatus(status, t('done'), 'ok');
  }
}

function makeBatches(items, maxItems = BATCH_MAX_ITEMS) {
  const batches = [];
  let cur = [];
  let chars = 0;
  for (const it of items) {
    const len = it.texts.join('').length;
    if (cur.length && (cur.length >= maxItems || chars + len > BATCH_MAX_CHARS)) {
      batches.push(cur);
      cur = [];
      chars = 0;
    }
    cur.push(it);
    chars += len;
  }
  if (cur.length) batches.push(cur);
  return batches;
}

async function runPool(list, fn, size) {
  let i = 0;
  let failure = null;
  const workers = Array.from({ length: Math.min(size, list.length) }, async () => {
    while (i < list.length && !failure) {
      const item = list[i++];
      try {
        await fn(item);
      } catch (err) {
        failure = err;
      }
    }
  });
  await Promise.all(workers);
  if (failure) throw failure;
}

async function translateBatch(batch, src, tgt, provider) {
  const payload = {
    mode: 'translate',
    provider,
    source: src,
    target: tgt,
    items: batch.map((it) => ({ id: it.id, slide: locLabel(it.loc), segs: it.sendTexts })),
  };
  let lastErr = null;
  for (let attempt = 0; attempt < 4; attempt++) {
    if (attempt) await new Promise((r) => setTimeout(r, 1500 * 2 ** attempt));
    let res;
    try {
      res = await apiRequest(payload);
    } catch {
      lastErr = new Error(t('noConnection'));
      continue;
    }
    if (handleAuthFailure(res.status)) {
      const e = new Error(t('sessionExpired'));
      e.authFailure = true;
      throw e;
    }
    if (res.ok) {
      return {
        translations: Array.isArray(res.data.translations) ? res.data.translations : [],
        usage: res.data.usage || {},
        glossaryTerms: res.data.glossaryTerms || [],
        model: res.data.model || '',
      };
    }
    lastErr = new Error(res.data.error || t('translateFailedCode', { code: res.status }));
    if (!res.data.retryable) break;
  }
  throw lastErr;
}

function validTranslation(it, segs) {
  return Array.isArray(segs) && segs.length === it.texts.length;
}

// Zet het antwoord van de AI om naar de definitieve tekst per segment, met
// de vangnetten die de opmaak beschermen.
function finalizeSegments(it, segs, report) {
  const orig = it.texts;
  SYMBOL_LOOKUP = new Map((orig.join('').match(PUA_RE) || []).map((ch, i) => [i + 1, ch]));
  if (!Array.isArray(segs) || !segs.some((s) => String(s || '').trim())) {
    report.untranslated.push({ loc: it.loc, before: orig.join('') });
    return null;
  }
  let out;
  if (segs.length === orig.length) {
    out = orig.map((o, i) => (it.fixed[i] ? o : keepEdges(o, String(segs[i] ?? ''))));
  } else {
    // Ander aantal segmenten: volledige vertaling in het eerste
    // tekstsegment, de andere tekstsegmenten leeg. Tekst klopt, enkel de
    // opmaak binnen de alinea (bv. één vet woord) gaat verloren.
    const textual = segs.map((s) => String(s ?? '')).join(' ').replace(PUA_RE, '').replace(SYM_TOKEN_RE, '');
    const first = it.fixed.indexOf(false);
    out = orig.map((o, i) => (it.fixed[i] ? o : i === first ? keepEdges(o, textual.replace(/\s+/g, ' ').trim()) : ''));
    report.simplified.push({ loc: it.loc, before: orig.join(''), after: out.join('') });
  }
  // Symbool-tekens (pijltjes, vinkjes uit Wingdings) terugzetten. De AI kreeg
  // ze als plaatshouders ⟦S1⟧, ⟦S2⟧… omdat ze die tekens zelf niet goed
  // overneemt. Ontbreekt een plaatshouder toch, dan zetten we het symbool
  // terug op dezelfde plek (vooraan of achteraan het segment); enkel als dat
  // niet kan, blijft het originele segment staan.
  out = out.map((s, i) => restoreSymbols(orig[i], s, () => report.symbols.push({ loc: it.loc, before: orig.join('') })));
  return out;
}

// ------------------------------------------------------------
// Symbolen (Wingdings/Symbol-tekens uit de Unicode "private use area")
// ------------------------------------------------------------
const SYM_TOKEN_RE = /⟦S(\d+)⟧/g;

function encodeSymbols(texts) {
  let n = 0;
  return texts.map((txt) => txt.replace(PUA_RE, () => `⟦S${++n}⟧`));
}

function restoreSymbols(orig, translated, onFail) {
  const syms = orig.match(PUA_RE) || [];
  // Plaatshouders → echte tekens. Nummering loopt over de hele alinea, dus
  // per segment zoeken we het teken op via de volgorde in de alinea.
  let s = translated.replace(SYM_TOKEN_RE, (m, k) => SYMBOL_LOOKUP.get(Number(k)) || '');
  if (!syms.length) return s.replace(PUA_RE, '');
  const have = (s.match(PUA_RE) || []).join('');
  if (have === syms.join('')) return s;
  // Ontbrekend symbool: zat het vooraan of achteraan het segment?
  const core = orig.replace(/^[\s\u00a0]+|[\s\u00a0]+$/g, '');
  const lead = orig.match(/^[\s\u00a0]*/)[0];
  const startSym = core.match(/^([\uE000-\uF8FF]+)([\s\u00a0]*)/u);
  const endSym = core.match(/([\s\u00a0]*)([\uE000-\uF8FF]+)$/u);
  let body = s.replace(PUA_RE, '').replace(/^[\s\u00a0]+|[\s\u00a0]+$/g, '');
  const trail = orig.match(/[\s\u00a0]*$/)[0];
  if (startSym && startSym[1].length === syms.length) return lead + startSym[1] + startSym[2] + body + trail;
  if (endSym && endSym[2].length === syms.length) return lead + body + endSym[1] + endSym[2] + trail;
  onFail();
  return orig;
}

// Wordt per alinea gevuld in finalizeSegments (nummer → symbool).
let SYMBOL_LOOKUP = new Map();

// Behoud de spaties/tabs vooraan en achteraan het oorspronkelijke segment.
function keepEdges(orig, translated) {
  const lead = orig.match(/^[\s ]*/)[0];
  const trail = orig.match(/[\s ]*$/)[0];
  const core = translated.replace(/^[\s ]+|[\s ]+$/g, '');
  if (!core) return '';
  return lead + core + trail;
}

function setLanguage(doc, src, tgtTag) {
  let changed = false;
  for (const name of ['rPr', 'endParaRPr', 'defRPr']) {
    for (const el of doc.getElementsByTagNameNS(NS_A, name)) {
      const lang = el.getAttribute('lang');
      if (lang && lang.toLowerCase().split('-')[0] === src && lang !== tgtTag) {
        el.setAttribute('lang', tgtTag);
        changed = true;
      }
    }
  }
  return changed;
}

function outputName(name, src, tgt) {
  const ext = (name.match(/\.(pptx|idml)$/i) || ['.pptx'])[0];
  const base = name.slice(0, name.length - ext.length);
  const re = new RegExp(`([_\\- ])${LANGS[src].code}$`, 'i');
  const out = re.test(base) ? base.replace(re, `$1${LANGS[tgt].code}`) : `${base}_${LANGS[tgt].code}`;
  return out + ext.toLowerCase();
}

// Controleert of elke woordenlijst-term die in de brontekst voorkomt, ook in
// de vertaling terechtkwam.
function checkGlossary(items, results, terms, report) {
  const applied = [];
  const missing = [];
  for (const [src, tgt] of terms) {
    const s = src.toLowerCase();
    const sStem = s.length > 5 ? s.replace(/(en|es|e|s|n)$/u, '') : s;
    const t = tgt.toLowerCase();
    const tStem = t.length > 5 ? t.replace(/(en|es|e|s|n)$/u, '') : t;
    let found = 0;
    let ok = 0;
    for (const it of items) {
      const before = it.texts.join('').toLowerCase();
      if (!before.includes(s) && !before.includes(sStem)) continue;
      const out = results.get(it.id);
      if (!Array.isArray(out)) continue;
      found++;
      const after = out.join('').toLowerCase();
      if (after.includes(t) || after.includes(tStem)) ok++;
      else missing.push({ loc: it.loc, src, tgt, after: out.join('') });
    }
    if (found) applied.push({ src, tgt, found, ok });
  }
  report.glossaryMissing = missing;
  return applied;
}

function renderResult(r, scroll) {
  const card = $('resultCard');
  const idml = r.format === 'idml';
  const modelName = r.provider ? `${t(r.provider === 'gpt' ? 'modelGpt' : 'modelClaude')}${r.model ? ' – ' + r.model : ''}` : '';
  $('resultSub').textContent = t(idml ? 'resultSubIdml' : 'resultSub', { file: r.fileName, src: langLabel(r.src), tgt: langLabel(r.tgt) })
    + (modelName ? t('viaModel', { model: modelName }) : '');
  $('resultStats').innerHTML = [
    [r.unitCount, t(idml ? 'statPages' : 'statSlides')],
    [r.paraCount, t('statParas')],
    [r.glossaryCheck.length, t('statTerms')],
    [Math.round((r.usage.inputTokens + r.usage.outputTokens) / 1000) + 'K', t('statTokens')],
  ].map(([n, l]) => `<div class="stat"><b>${esc(n)}</b><span>${esc(l)}</span></div>`).join('');

  const rep = r.report;
  // Symbool-tekens (Wingdings-pijltjes) zijn buiten PowerPoint onleesbaar.
  const show = (txt) => esc(String(txt).replace(PUA_RE, '').replace(/\s+/g, ' ').trim());
  const slideLbl = (loc) => esc(locLabel(loc));
  const title = (key) => `<h3 class="part-subtitle">${esc(t(key))}</h3>`;
  const sub = (key) => `<p class="part-sub">${esc(t(key))}</p>`;
  const list = (rows, render) => (rows.length
    ? `<ul class="report-list">${rows.map(render).join('')}</ul>`
    : `<p class="report-empty">${esc(t('none'))}</p>`);
  let html = '';

  if (idml) {
    html += `<div class="info-banner">${esc(t('idmlNextSteps'))}</div>`;
    if (rep.idmlLanguage && !rep.idmlLanguage.ok) html += `<div class="info-banner">${esc(t('idmlLangMissing'))}</div>`;
  }
  html += title('repLongerTitle') + sub(idml ? 'repLongerSubIdml' : 'repLongerSub');
  html += list(rep.longer, (x) => `<li><span class="ranked-cat">${slideLbl(x.loc)}</span><span class="txt">${show(x.after)}<div class="orig">${show(x.before)}</div></span><span class="pill issue">+${Math.round((x.after.length / x.before.length - 1) * 100)}%</span></li>`);

  if (rep.glossaryMissing && rep.glossaryMissing.length) {
    html += title('repGlossTitle');
    html += list(rep.glossaryMissing, (x) => `<li><span class="ranked-cat">${slideLbl(x.loc)}</span><span class="txt">${show(x.after)}<div class="orig">${esc(t('repExpected', { src: x.src, tgt: x.tgt }))}</div></span><span class="pill issue">${esc(t('pillTerm'))}</span></li>`);
  }

  if (rep.simplified.length) {
    html += title('repSimplTitle') + sub('repSimplSub');
    html += list(rep.simplified, (x) => `<li><span class="ranked-cat">${slideLbl(x.loc)}</span><span class="txt">${show(x.after)}<div class="orig">${show(x.before)}</div></span></li>`);
  }

  const notDone = rep.untranslated.concat(rep.symbols);
  if (notDone.length) {
    html += title('repNotTitle') + sub('repNotSub');
    html += list(notDone, (x) => `<li><span class="ranked-cat">${slideLbl(x.loc)}</span><span class="txt">${show(x.before)}</span><span class="pill negative">${esc(t('pillOriginal'))}</span></li>`);
  }

  if (r.glossaryCheck.length) {
    html += title('repTermsTitle');
    html += '<div class="term-chips">' + r.glossaryCheck
      .map((g) => `<span class="term-chip">${esc(g.src)} → ${esc(g.tgt)}</span>`).join('') + '</div>';
  }

  html += title('repSkippedTitle') + sub(idml ? 'repSkippedIdml' : (r.includeNotes ? 'repSkippedNotes' : 'repSkippedNoNotes'));

  $('reportBody').innerHTML = html;
  card.style.display = 'block';
  if (scroll) card.scrollIntoView({ behavior: 'smooth', block: 'start' });
}


// ============================================================
// Admin: woordenlijst beheren
// ============================================================
let parsedGlossary = null;
wireDropzone('glossaryDropzone', 'glossaryFileInput', handleGlossaryFile);

function updateGlossaryCurrentText() {
  const el = $('glossaryCurrent');
  if (!glossaryInfo || !glossaryInfo.available) {
    setStatus(el, t('glossaryNoneAdmin'), 'err');
    return;
  }
  const langs = (glossaryInfo.languages || []).map(langLabel).join(', ');
  setStatus(el, glossaryInfo.fileName && glossaryInfo.updatedAt
    ? t('glossaryCurrentFile', { n: glossaryInfo.terms, langs, file: glossaryInfo.fileName, date: formatDate(glossaryInfo.updatedAt) })
    : t('glossaryCurrent', { n: glossaryInfo.terms, langs }));
}

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        resolve(XLSX.read(e.target.result, { type: 'array' }));
      } catch {
        reject(new Error(t('excelReadFail')));
      }
    };
    reader.onerror = () => reject(new Error(t('fileReadFail')));
    reader.readAsArrayBuffer(file);
  });
}

async function handleGlossaryFile(file) {
  const st = $('glossaryStatus');
  setFileLabel('glossaryFname', file.name);
  $('glossaryUpdateBtn').disabled = true;
  parsedGlossary = null;
  setStatus(st, t('reading'));
  let wb;
  try {
    wb = await readWorkbook(file);
  } catch (err) {
    setStatus(st, err.message, 'err');
    return;
  }
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
  // Koprij zoeken: eerste rij met minstens twee herkende taalnamen.
  let headerIdx = -1;
  let colMap = {};
  for (let i = 0; i < Math.min(rows.length, 20); i++) {
    const map = {};
    rows[i].forEach((cell, c) => {
      const lang = HEADER_MAP[String(cell).trim().toLowerCase()];
      if (lang && !(lang in map)) map[lang] = c;
    });
    if (Object.keys(map).length >= 2) {
      headerIdx = i;
      colMap = map;
      break;
    }
  }
  if (headerIdx < 0) {
    setStatus(st, t('noHeader'), 'err');
    return;
  }
  const languages = Object.keys(LANGS).filter((l) => l in colMap);
  const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();
  const data = rows.slice(headerIdx + 1)
    .map((r) => Object.fromEntries(languages.map((l) => [l, clean(r[colMap[l]])])))
    .filter((o) => languages.filter((l) => o[l]).length >= 2);
  if (!data.length) {
    setStatus(st, t('noRows'), 'err');
    return;
  }
  // Waarschuwingen: dubbele termen met verschillende vertaling, lege cellen.
  const warnings = [];
  const byKey = new Map();
  for (const o of data) {
    const k = (o[languages[0]] || '').toLowerCase();
    if (!k) continue;
    if (byKey.has(k)) {
      const prev = byKey.get(k);
      const diff = languages.filter((l) => prev[l] && o[l] && prev[l] !== o[l]);
      if (diff.length) warnings.push(t('dupWarn', { term: o[languages[0]], langs: diff.map(langLabel).join(', ') }));
    } else {
      byKey.set(k, o);
    }
  }
  const empty = data.reduce((n, o) => n + languages.filter((l) => !o[l]).length, 0);
  if (empty) warnings.push(t('emptyWarn', { n: empty }));
  parsedGlossary = { languages, rows: data, fileName: file.name };
  setStatus(st, [
    t('glossaryParsed', { n: data.length, langs: languages.map(langLabel).join(', ') }),
    warnings.length ? t('warnPrefix', { list: warnings.join('; ') }) : '',
    t('confirmClick', { btn: t('glossaryUpdateBtn') }),
  ].filter(Boolean).join(' '), warnings.length ? 'err' : '');
  $('glossaryUpdateBtn').disabled = false;
}

$('glossaryUpdateBtn').addEventListener('click', async () => {
  if (!parsedGlossary) return;
  const st = $('glossaryStatus');
  $('glossaryUpdateBtn').disabled = true;
  setStatus(st, t('updating'));
  try {
    const { ok, status, data } = await apiRequest({ mode: 'glossary_put', ...parsedGlossary });
    if (handleAuthFailure(status)) return;
    if (!ok) {
      setStatus(st, data.error || t('updateFailed'), 'err');
      $('glossaryUpdateBtn').disabled = false;
      return;
    }
    setStatus(st, t('termsSaved', { n: data.bewaard }), 'ok');
    parsedGlossary = null;
    await loadGlossaryInfo();
  } catch (err) {
    setStatus(st, t('updateFailedMsg', { msg: err.message }), 'err');
    $('glossaryUpdateBtn').disabled = false;
  }
});

$('glossaryExportBtn').addEventListener('click', async () => {
  const st = $('glossaryStatus');
  try {
    const { ok, status, data } = await apiRequest({ mode: 'glossary_get' });
    if (handleAuthFailure(status)) return;
    if (!ok) throw new Error(data.error || t('unknownError'));
    const g = data.glossary;
    if (!g || !g.rows || !g.rows.length) {
      setStatus(st, t('noGlossaryYet'), 'err');
      return;
    }
    const aoa = [g.languages.map((l) => GLOSSARY_HEADERS[l] || l)]
      .concat(g.rows.map((r) => g.languages.map((l) => r[l] || '')));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!cols'] = g.languages.map(() => ({ wch: 28 }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Woordenlijst');
    XLSX.writeFile(wb, 'Woordenlijst_huidig.xlsx');
  } catch (err) {
    setStatus(st, t('downloadFailed', { msg: err.message }), 'err');
  }
});

// ============================================================
// Admin: gebruikers beheren — overgenomen van Feedbackloop
// ============================================================
let parsedUserRows = [];
wireDropzone('usersDropzone', 'usersFileInput', handleUsersFile);

async function handleUsersFile(file) {
  const st = $('usersStatus');
  setFileLabel('usersFname', file.name);
  setStatus(st, t('reading'));
  $('usersUpdateBtn').disabled = true;
  parsedUserRows = [];
  let wb;
  try {
    wb = await readWorkbook(file);
  } catch (err) {
    setStatus(st, err.message, 'err');
    return;
  }
  const sheetName = wb.SheetNames[0];
  const raw = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '', raw: false });
  const rows = raw
    .map((r) => {
      const n = {};
      for (const k in r) n[k.trim().toLowerCase()] = String(r[k] ?? '').trim();
      return { username: n.user || '', password: n.pw || '', role: (n.role || '').toLowerCase() };
    })
    .filter((r) => r.username || r.password);
  if (!rows.length) {
    setStatus(st, t('usersNoRows'), 'err');
    return;
  }
  parsedUserRows = rows;
  setStatus(st, t('usersParsed', { n: rows.length, sheet: sheetName }) + ' ' + t('confirmClick', { btn: t('usersUpdateBtn') }));
  $('usersUpdateBtn').disabled = false;
}

$('usersUpdateBtn').addEventListener('click', async () => {
  if (!parsedUserRows.length) return;
  const st = $('usersStatus');
  $('usersUpdateBtn').disabled = true;
  setStatus(st, t('updating'));
  try {
    const { ok, status, data } = await apiRequest({ mode: 'admin_upsert_users', users: parsedUserRows });
    if (handleAuthFailure(status)) return;
    if (!ok) {
      setStatus(st, (data && data.error) || t('updateFailed'), 'err');
      $('usersUpdateBtn').disabled = false;
      return;
    }
    let msg = t('usersUpdated', { u: data.updated, t: data.total });
    if (data.deleted) msg += ' ' + t('usersDeleted', { n: data.deleted });
    if (data.errors && data.errors.length) msg += ' ' + t('errorsPrefix', { list: data.errors.join('; ') });
    setStatus(st, msg, data.errors && data.errors.length ? 'err' : 'ok');
    parsedUserRows = [];
    if (!(data.errors && data.errors.length)) {
    }
  } catch (err) {
    setStatus(st, t('updateFailedMsg', { msg: err.message }), 'err');
    $('usersUpdateBtn').disabled = false;
  }
});

// ============================================================
// Taal van de app (zoals Winsol-Socrates)
// ============================================================
function refreshUiLanguage() {
  applyI18n();
  fillUiLangSelect($('uiLangLogin'));
  fillUiLangSelect($('uiLangApp'));
  fillLangSelects();
  fillProviderSelect();
  $('loginError').textContent = '';
  if (authRole) {
    $('topbarRole').textContent = authRole === 'admin' ? t('roleAdmin') : t('roleUser');
    if (glossaryInfo) updateGlossaryInfoText();
    if (authRole === 'admin' && glossaryInfo) updateGlossaryCurrentText();
  }
  if (lastResult) {
    renderResult(lastResult, false);
  }
  if (currentFile && !busy && !resultBlob) {
    const fileStatus = $('fileStatus');
    if (!fileStatus.classList.contains('err')) setStatus(fileStatus, t('fileReady', { size: (currentFile.size / 1048576).toFixed(1) }));
  }
}

for (const id of ['uiLangLogin', 'uiLangApp']) {
  $(id).addEventListener('change', (e) => {
    const v = e.target.value;
    uiLangOverride = v;
    saveUiLangSetting(v);
    refreshUiLanguage();
  });
}

refreshUiLanguage();
tryRestoreSession();
