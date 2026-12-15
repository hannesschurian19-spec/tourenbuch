'use strict';
/* Tourenbuch – Kletter- und Bergsport-Tagebuch
   Daten liegen lokal im App-Speicher (localStorage + IndexedDB für Fotos/Videos).
   „Sichern“ exportiert Tourenbericht.xlsx über das Teilen-Menü, „Laden“ stellt sie wieder her. */

// =====================================================================
// Konstanten & Speicher
// =====================================================================
const FILE_NAME = 'Tourenbericht.xlsx';
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const LS = {
  init: 'tb_init',
  sports: 'tb_sports',
  entries: 'tb_entries',
  dirty: 'tb_dirty',
  lastExport: 'tb_last_export',
  feedback: 'tb_feedback',
};

const SP_SHEET = 'Sportarten';
const FB_SHEET = 'Feedback';
const FB_HEAD = ['Datum', 'Uhrzeit', 'Seite', 'Beschreibung'];
const DATE_FMT = 'dd.mm.yyyy';

// =====================================================================
// Hilfsfunktionen
// =====================================================================
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const pad = n => String(n).padStart(2, '0');
const isoToday = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const hhmm = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const fmtNum = n => (n == null || n === '' || isNaN(n)) ? '' : String(Math.round(n * 100) / 100).replace('.', ',');
const parseNum = s => {
  if (s == null) return null;
  if (typeof s === 'number') return isFinite(s) ? s : null;
  let t = String(s).trim();
  if (t === '') return null;
  // Deutsche Schreibweise: „1.700“ oder „1.700,5“ = Tausenderpunkt
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '');
  t = t.replace(',', '.');
  const n = Number(t);
  return isFinite(n) ? n : null;
};
const loadJSON = (k, d) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch { return d; } };
const saveJSON = (k, v) => {
  try { localStorage.setItem(k, JSON.stringify(v)); }
  catch { alert('Der App-Speicher ist voll – die letzte Änderung konnte nicht gespeichert werden. Bitte über den Knopf oben rechts sichern.'); }
};

function toast(msg) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => t.classList.remove('show'), 2600);
}

// Excel-Datum (Seriennummer) <-> ISO-Text
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
function isoToSerial(s) {
  if (!s) return null;
  const [y, m, d] = String(s).split('-').map(Number);
  if (!y || !m || !d) return null;
  return (Date.UTC(y, m - 1, d) - EXCEL_EPOCH) / 864e5;
}
function toISODate(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') {
    const d = new Date(EXCEL_EPOCH + Math.round(v * 864e5));
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  }
  if (v instanceof Date) return isNaN(v) ? null : `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
  const s = String(v).trim();
  let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return `${y}-${pad(+m[2])}-${pad(+m[1])}`; }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${pad(+m[2])}-${pad(+m[3])}`;
  return null;
}
function toTime(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') { const mins = Math.round((v % 1) * 1440); return `${pad(Math.floor(mins / 60) % 24)}:${pad(mins % 60)}`; }
  if (v instanceof Date) return hhmm(new Date(v.getTime() + 30e3));
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? `${pad(+m[1])}:${m[2]}` : '';
}
const toTs = date => {
  if (!date) return Date.now();
  const [y, m, d] = String(date).split('-').map(Number);
  return new Date(y, (m || 1) - 1, d || 1, 12, 0, 0).getTime();
};
const fmtDate = t => { const d = new Date(t); return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`; };
const fmtDateISO = s => s ? fmtDate(toTs(s)) : '–';
const fmtDateShort = t => { const d = new Date(t); return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${String(d.getFullYear()).slice(2)}`; };

// =====================================================================
// IndexedDB-Speicher für Fotos & Videos
// =====================================================================
const idb = (() => {
  let p;
  const open = () => p || (p = new Promise((res, rej) => {
    const r = indexedDB.open('tourenbericht', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result);
    r.onerror = () => { p = null; rej(r.error); };
  }));
  const tx = async (mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction('kv', mode);
      const req = fn(t.objectStore('kv'));
      t.oncomplete = () => res(req && req.result);
      t.onerror = () => rej(t.error);
      // z. B. Speicher voll: Transaktion wird abgebrochen, ohne onerror
      t.onabort = () => rej(t.error || new Error('Speichern abgebrochen'));
    });
  };
  return {
    get: k => tx('readonly', s => s.get(k)),
    set: (k, v) => tx('readwrite', s => s.put(v, k)),
    del: k => tx('readwrite', s => s.delete(k)),
  };
})();

// =====================================================================
// Zustand
// =====================================================================
const state = {
  sports: [],
  entries: [],
};

const ui = {
  recentExpanded: false,
  sportSearch: '',
  homeSportSearch: '',
  range: 'all',
  filterTags: [],
  filterStyles: [],
  chartMode: 'max', // 'max' = schwerste Route, 'count' = Anzahl Routen
  addPicker: false,
  sync: false,
  help: false,
  rename: null,
  mpOpen: null,     // geöffnete Mehrfachauswahl (Dropdown)
  inline: null,     // { id, part } – Feld, das gerade direkt in der Eintragsansicht bearbeitet wird
};

let form = null;         // aktuelles Eintragsformular
let sportBuilder = null; // Formular für neue Sportart
let fbForm = null;
let afterRender = [];

const sportById = id => state.sports.find(s => s.id === id);
const entryById = id => state.entries.find(e => e.id === id);
const entriesOfSport = sportId => state.entries.filter(e => e.sportId === sportId).sort(sortEntriesDesc);
const sortEntriesDesc = (a, b) => (b.date || '').localeCompare(a.date || '') || (b.createdAt || '').localeCompare(a.createdAt || '');

function saveSports() { saveJSON(LS.sports, state.sports); markDirty(); }
function saveEntries() { saveJSON(LS.entries, state.entries); markDirty(); }
function markDirty() { localStorage.setItem(LS.dirty, '1'); updateSaveBadge(); }

// =====================================================================
// Skalen- & Routen-Helfer
// =====================================================================
function activeScale(sport) {
  if (!sport?.scaleFamily) return '';
  return sport.scale || SCALES.FAMILIES[sport.scaleFamily]?.defaultScale || '';
}

function routeDisplayGrade(route, targetScale) {
  if (!route?.grade) return '';
  const srcScale = route.scale || targetScale;
  return SCALES.convert(route.grade, srcScale, targetScale);
}

function routeIndex(route, sport) {
  if (!route?.grade || !sport?.scaleFamily) return null;
  const srcScale = route.scale || activeScale(sport);
  return SCALES.indexOf(route.grade, srcScale);
}

// Eine Route kann mehrere Begehungsarten haben; gespeichert als Text „Vorstieg, Rotpunkt“
const styleList = r => String(r?.style || '').split(',').map(s => s.trim()).filter(Boolean);
const hasStyle = (r, filter) => !filter.length || styleList(r).some(s => filter.includes(s));

// Toprope und Vorstieg (kann Sturz/Pause enthalten) zählen nicht für „schwerste“ Werte und sind im Diagramm
// nur sichtbar, wenn genau diese Begehungsart als Filter gewählt ist
const EXCLUDE_STYLES = ['Toprope', 'Vorstieg'];
const notToprope = r => !styleList(r).some(s => EXCLUDE_STYLES.includes(s));

function matchingRoutes(entry, sport, tagsFilter = [], stylesFilter = [], excludeToprope = false) {
  const routes = entry.routes || [];
  if (tagsFilter.length && !(entry.tags || []).some(t => tagsFilter.includes(t))) return [];
  return routes.filter(r => hasStyle(r, stylesFilter) && (!excludeToprope || notToprope(r)));
}

// Aufklappbare Mehrfachauswahl (Dropdown mit Häkchen), z. B. für Disziplin und Begehungsart.
// key: eindeutiger Name (ui.mpOpen), options: Werte, selected: gewählte Werte, act/attrs: Aktion beim Antippen
function multiPickHTML(key, options, selected, { act, attrs = '', empty = 'Auswählen', cls = '' } = {}) {
  const open = ui.mpOpen === key;
  const opts = [...new Set([...options, ...selected])];
  const txt = selected.length ? selected.join(', ') : empty;
  return `<div class="mpick ${cls} ${open ? 'open' : ''}">
    <button type="button" class="mpick-btn ${selected.length ? '' : 'is-empty'}" data-act="mpToggle" data-mp="${esc(key)}" aria-expanded="${open}"><span>${esc(txt)}</span></button>
    ${open ? `<div class="mpick-list" role="group">
      ${opts.map(o => `<button type="button" class="mpick-opt ${selected.includes(o) ? 'on' : ''}" data-act="${act}" data-v="${esc(o)}" ${attrs}><span class="mpick-check">${selected.includes(o) ? '✓' : ''}</span>${esc(o)}</button>`).join('')}
    </div>` : ''}
  </div>`;
}
function tagsLabel(sp) { return sp.kind === 'routes' ? 'Disziplin' : 'Tags'; }

function hardestRouteOf(entries, sport, tagsFilter = [], stylesFilter = [], excludeToprope = false) {
  const sc = activeScale(sport);
  let best = null;
  for (const e of entries) {
    for (const r of matchingRoutes(e, sport, tagsFilter, stylesFilter, excludeToprope)) {
      const idx = routeIndex(r, sport);
      if (idx == null) continue;
      if (!best || idx > best.idx) {
        best = { idx, grade: routeDisplayGrade(r, sc), route: r, entry: e };
      }
    }
  }
  return best;
}

function entryTitle(e, sport) {
  const d = e.data || {};
  return d.gebiet || d.berg || d.route || d.ort || d.name || (d.bemerkung ? d.bemerkung.slice(0, 48) : '') || sport?.name || 'Tour';
}

function entrySummaryRight(e, sport) {
  if (!sport) return '';
  if (sport.kind === 'routes') {
    const sc = activeScale(sport);
    const best = hardestRouteOf([e], sport);
    const n = (e.routes || []).length;
    if (best) return `${best.grade}${n > 1 ? ` · ${n} R.` : ''}`;
    return n ? `${n} ${n === 1 ? 'Route' : 'Routen'}` : '';
  }
  const d = e.data || {};
  if (d.hm != null && d.hm !== '') return `${fmtNum(d.hm)} hm`;
  if (d.hoehe != null && d.hoehe !== '') return `${fmtNum(d.hoehe)} m`;
  // Fallback für eigene Sportarten mit erstem Zahlenfeld
  for (const f of sport.fields || []) {
    if (f.type === 'number' && d[f.key] != null && d[f.key] !== '') {
      return `${fmtNum(d[f.key])}${f.unit ? ' ' + f.unit : ''}`;
    }
    if (f.type === 'grade' && d[f.key]) {
      const sc = activeScale(sport);
      return SCALES.convert(d[f.key], d[`${f.key}_scale`] || sc, sc);
    }
  }
  return '';
}

// =====================================================================
// Excel Export / Import (ein Blatt pro Sportart)
// =====================================================================
function sanitizeSheet(n) {
  const s = String(n || 'Sportart').replace(/[\\/?*[\]:]/g, '').replace(/^'+|'+$/g, '').trim();
  return (s || 'Sportart').slice(0, 31);
}
function uniqueSheet(name, takenSet) {
  const base = sanitizeSheet(name);
  let s = base, i = 2;
  while (takenSet.has(s.toLowerCase())) { const suf = ` ${i++}`; s = base.slice(0, 31 - suf.length) + suf; }
  takenSet.add(s.toLowerCase());
  return s;
}
function setDateFormat(ws, col, rows) {
  for (let r = 1; r <= rows; r++) {
    const c = ws[XLSX.utils.encode_cell({ r, c: col })];
    if (c && c.t === 'n') c.z = DATE_FMT;
  }
}

function sportsOverviewSheet() {
  const head = ['ID', 'Name', 'Typ', 'Blatt', 'Skalenfamilie', 'Skala', 'Diagramm', 'Tags', 'Stile', 'Erstellt', 'Felder (JSON)'];
  const aoa = [head, ...state.sports.map(s => [
    s.id, s.name, s.kind, s.sheet || sanitizeSheet(s.name),
    s.scaleFamily || '', s.scale || '', s.showChart ? 'ja' : 'nein',
    (s.tags || []).join(', '), (s.styles || []).join(', '),
    isoToSerial(s.created || isoToday()), JSON.stringify(s.fields || []),
  ])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  setDateFormat(ws, 9, state.sports.length);
  ws['!cols'] = [{ wch: 14 }, { wch: 18 }, { wch: 10 }, { wch: 18 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 30 }, { wch: 36 }, { wch: 12 }, { wch: 50 }];
  return ws;
}

function sportEntriesSheet(sport) {
  const list = entriesOfSport(sport.id).slice().reverse(); // chronologisch für Excel
  const fields = sport.fields || [];
  if (sport.kind === 'routes') {
    const head = ['Eintrag-ID', 'Datum', 'Disziplinen', ...fields.map(f => f.label), 'Grad', 'Skala', 'Route', 'Stil', 'Hauptbild'];
    const rows = [];
    for (const e of list) {
      const d = e.data || {};
      const base = [e.id, isoToSerial(e.date), (e.tags || []).join(', '), ...fields.map(f => d[f.key] ?? null)];
      const rs = e.routes?.length ? e.routes : [{ grade: '', scale: activeScale(sport), name: '', style: '' }];
      for (const r of rs) {
        rows.push([...base, r.grade || null, r.scale || activeScale(sport), r.name || null, r.style || null, e.photo || null]);
      }
    }
    const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
    setDateFormat(ws, 1, rows.length);
    ws['!cols'] = [{ wch: 14 }, { wch: 12 }, { wch: 22 }, ...fields.map(f => ({ wch: f.type === 'textarea' ? 36 : 18 })), { wch: 10 }, { wch: 10 }, { wch: 26 }, { wch: 14 }, { wch: 18 }];
    return ws;
  }
  const head = ['Eintrag-ID', 'Datum', ...fields.map(f => f.unit ? `${f.label} (${f.unit})` : f.label), ...(sport.tags?.length ? ['Tags'] : []), 'Hauptbild'];
  const rows = list.map(e => {
    const d = e.data || {};
    return [
      e.id, isoToSerial(e.date),
      ...fields.map(f => {
        if (f.type === 'grade' && d[f.key]) return `${d[f.key]}${d[`${f.key}_scale`] ? ` [${d[`${f.key}_scale`]}]` : ''}`;
        return d[f.key] ?? null;
      }),
      ...(sport.tags?.length ? [(e.tags || []).join(', ')] : []),
      e.photo || null,
    ];
  });
  const ws = XLSX.utils.aoa_to_sheet([head, ...rows]);
  setDateFormat(ws, 1, rows.length);
  ws['!cols'] = [{ wch: 14 }, { wch: 12 }, ...fields.map(f => ({ wch: f.type === 'textarea' ? 40 : 18 })), ...(sport.tags?.length ? [{ wch: 20 }] : []), { wch: 18 }];
  return ws;
}

function feedbackSheet(list) {
  const rows = [...list].sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  const ws = XLSX.utils.aoa_to_sheet([FB_HEAD, ...rows.map(f => [isoToSerial(f.date), f.time, f.page, fbText(f)])]);
  setDateFormat(ws, 0, rows.length);
  ws['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 30 }, { wch: 100 }];
  return ws;
}

function buildWorkbook() {
  const wb = XLSX.utils.book_new();
  const taken = new Set([SP_SHEET.toLowerCase(), FB_SHEET.toLowerCase()]);
  XLSX.utils.book_append_sheet(wb, sportsOverviewSheet(), SP_SHEET);
  for (const sp of state.sports) {
    const sName = uniqueSheet(sp.sheet || sp.name, taken);
    sp.sheet = sName;
    XLSX.utils.book_append_sheet(wb, sportEntriesSheet(sp), sName);
  }
  const fb = feedbackList();
  if (fb.length) XLSX.utils.book_append_sheet(wb, feedbackSheet(fb), FB_SHEET);
  return wb;
}

function exportExcel() {
  const wb = buildWorkbook();
  const ab = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  const file = new File([ab], FILE_NAME, { type: XLSX_TYPE });
  const done = () => {
    localStorage.removeItem(LS.dirty);
    localStorage.setItem(LS.lastExport, String(Date.now()));
    toast('Gesichert');
    render();
  };
  if (navigator.canShare && navigator.canShare({ files: [file] }) && matchMedia('(pointer: coarse)').matches) {
    navigator.share({ files: [file] }).then(done).catch(e => { if (e.name !== 'AbortError') alert('Teilen fehlgeschlagen: ' + e.message); });
  } else {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(file); a.download = FILE_NAME;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    done();
  }
}

async function importExcel(file) {
  let wb;
  try { wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }); }
  catch { alert('Die Datei konnte nicht gelesen werden.'); return; }

  // Unterstützung für neues Mehrblatt-Format (Blatt „Sportarten“)
  if (wb.Sheets[SP_SHEET]) {
    const spRows = XLSX.utils.sheet_to_json(wb.Sheets[SP_SHEET], { header: 1, raw: true, defval: null }).slice(1);
    const sports = [];
    for (const r of spRows) {
      if (!r[0]) continue;
      let fields = [];
      try { fields = JSON.parse(r[10] || '[]'); } catch { fields = []; }
      if (!Array.isArray(fields)) fields = [];
      fields = fields.filter(f => f && typeof f.key === 'string').map(f => ({ ...f, label: String(f.label ?? f.key), ...(f.type === 'chips' ? { options: Array.isArray(f.options) ? f.options.map(String) : String(f.options ?? '').split(',').map(x => x.trim()).filter(Boolean) } : {}) }));
      sports.push({
        // IDs landen in HTML-Attributen und Links: nur einfache Zeichen zulassen
        id: /^[\w-]+$/.test(String(r[0])) ? String(r[0]) : 'sp_' + uid(),
        name: String(r[1] ?? 'Sportart'),
        kind: String(r[2] || 'tour'),
        sheet: String(r[3] || sanitizeSheet(r[1])),
        scaleFamily: r[4] ? String(r[4]) : null,
        scale: r[5] ? String(r[5]) : '',
        showChart: String(r[6] || '').toLowerCase() === 'ja',
        tags: String(r[7] ?? '').split(',').map(x => x.trim()).filter(Boolean),
        styles: String(r[8] ?? '').split(',').map(x => x.trim()).filter(Boolean),
        created: toISODate(r[9]) || isoToday(),
        fields,
      });
    }
    const entries = [];
    for (const sp of sports) {
      const ws = wb.Sheets[sp.sheet] || wb.Sheets[sp.name];
      if (!ws) continue;
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
      const head = rows[0] || [];
      const dataRows = rows.slice(1);
      if (sp.kind === 'routes') {
        const byId = new Map();
        for (const r of dataRows) {
          const date = toISODate(r[1]);
          if (!date) continue;
          const eid = r[0] ? String(r[0]) : uid();
          const fields = sp.fields || [];
          const gradeCol = 3 + fields.length;
          if (!byId.has(eid)) {
            const data = {};
            fields.forEach((f, idx) => {
              const v = r[3 + idx];
              data[f.key] = f.type === 'number' ? parseNum(v) : (v != null ? String(v).trim() : '');
            });
            byId.set(eid, {
              id: eid,
              sportId: sp.id,
              date,
              createdAt: `${date}T12:00`,
              data,
              tags: String(r[2] ?? '').split(',').map(x => x.trim()).filter(Boolean),
              routes: [],
              photo: r[gradeCol + 4] ? String(r[gradeCol + 4]) : '',
            });
          }
          const gr = r[gradeCol] != null ? String(r[gradeCol]).trim() : '';
          const sc = r[gradeCol + 1] != null ? String(r[gradeCol + 1]).trim() : activeScale(sp);
          const nm = r[gradeCol + 2] != null ? String(r[gradeCol + 2]).trim() : '';
          const st = r[gradeCol + 3] != null ? String(r[gradeCol + 3]).trim() : '';
          if (gr || nm || st) byId.get(eid).routes.push({ grade: gr, scale: sc, name: nm, style: st });
        }
        entries.push(...byId.values());
      } else {
        const fields = sp.fields || [];
        const hasTags = !!(sp.tags?.length && head[2 + fields.length] === 'Tags');
        const photoCol = 2 + fields.length + (hasTags ? 1 : 0);
        for (const r of dataRows) {
          const date = toISODate(r[1]);
          if (!date) continue;
          const data = {};
          fields.forEach((f, idx) => {
            const v = r[2 + idx];
            if (f.type === 'number') data[f.key] = parseNum(v);
            else if (f.type === 'grade' && v != null) {
              const m = String(v).match(/^(.+?)\s*\[([a-z]+)\]$/i);
              if (m) { data[f.key] = m[1].trim(); data[`${f.key}_scale`] = m[2]; }
              else data[f.key] = String(v).trim();
            } else data[f.key] = v != null ? String(v).trim() : '';
          });
          entries.push({
            id: r[0] ? String(r[0]) : uid(),
            sportId: sp.id,
            date,
            createdAt: `${date}T12:00`,
            data,
            tags: hasTags ? String(r[2 + fields.length] ?? '').split(',').map(x => x.trim()).filter(Boolean) : [],
            routes: [],
            photo: r[photoCol] ? String(r[photoCol]) : '',
          });
        }
      }
    }
    const fbs = [];
    if (wb.Sheets[FB_SHEET]) {
      const fbRows = XLSX.utils.sheet_to_json(wb.Sheets[FB_SHEET], { header: 1, raw: true, defval: null });
      // Altes Format hatte zusätzlich eine Spalte „Überschrift“ (Index 3) vor der Beschreibung
      const oldFormat = (fbRows[0] || []).includes('Überschrift');
      for (const r of fbRows.slice(1)) {
        const text = (oldFormat ? [r[3], r[4]] : [r[3]]).map(v => String(v ?? '').trim()).filter(Boolean).join('\n');
        if (text) fbs.push({ id: uid(), date: toISODate(r[0]) || isoToday(), time: toTime(r[1]), page: String(r[2] ?? ''), text });
      }
    }
    if (!confirm(`Daten aus „${file.name}“ laden?\n\n${sports.length} Sportarten, ${entries.length} Touren${fbs.length ? `, ${fbs.length} Feedback` : ''}.\n\nDie aktuellen Daten auf diesem Gerät werden dadurch ersetzt.`)) return;
    state.sports = sports;
    state.entries = entries;
    saveJSON(LS.sports, state.sports);
    saveJSON(LS.entries, state.entries);
    saveJSON(LS.feedback, fbs);
    migrate();
    localStorage.setItem(LS.init, '1');
    localStorage.removeItem(LS.dirty);
    toast('Daten geladen');
    go('#/');
    return;
  }

  alert(`Das ist keine gültige Tourenbericht-Datei (Blatt „${SP_SHEET}“ fehlt).`);
}

function lastExportText() {
  const t = +localStorage.getItem(LS.lastExport);
  if (!t) return 'Noch nie gesichert';
  const days = Math.floor((Date.now() - t) / 864e5);
  return `Gesichert: ${fmtDate(t)}, ${hhmm(new Date(t))} Uhr${days >= 1 ? ` (vor ${days} ${days === 1 ? 'Tag' : 'Tagen'})` : ''}`;
}
function saveBadge() {
  const dirty = !!localStorage.getItem(LS.dirty);
  return dirty
    ? '<button class="sync s-warn" data-act="openSync" title="Nicht gesichert" aria-label="Nicht gesichert, Daten öffnen">✕</button>'
    : '<button class="sync s-ok" data-act="openSync" title="Gesichert" aria-label="Gesichert, Daten öffnen">✓</button>';
}
function updateSaveBadge() { const b = $('.sync'); if (b) b.outerHTML = saveBadge(); }

// =====================================================================
// Feedback
// =====================================================================
const feedbackList = () => loadJSON(LS.feedback, []);
// Früher gab es Überschrift + Beschreibung; jetzt nur noch ein Textfeld
const fbText = f => [f.title, f.text].map(v => String(v ?? '').trim()).filter(Boolean).join('\n');
function saveFeedback(list) { saveJSON(LS.feedback, list); markDirty(); }
function pageLabel() {
  const { parts: p } = route();
  if (p[0] === 'sport' && p[1]) return `Sportart „${sportById(p[1])?.name || '?'}“`;
  if (p[0] === 'new-sport') return 'Neue Sportart';
  if (p[0] === 'entry' && p[1] === 'new') return 'Neue Tour';
  if (p[0] === 'entry' && p[1]) return `Tour „${entryTitle(entryById(p[1]) || {}, sportById(entryById(p[1])?.sportId))}“`;
  return 'Startseite';
}
function viewFeedbackList() {
  const list = feedbackList().sort((a, b) => (b.date + b.time).localeCompare(a.date + a.time));
  return `${header('Feedback', { back: ui.fbFrom?.hash || '#/', fb: false })}
  <main>
    <a class="btn add" href="#/fb/new">+ Feedback</a>
    <div class="list fb-list" data-tl="date">
      ${list.map(f => swipeWrap(`<a class="row fb-row" href="#/fb/${f.id}"><span class="row-name fb-text"><span class="fb-line">${esc(fbText(f))}</span>
        <small class="muted">${fmtDate(toTs(f.date))}, ${esc(f.time)} · ${esc(f.page)}</small></span><span class="chev">›</span></a>`, 'fb', `data-id="${esc(f.id)}" data-tl-key="${esc(f.date || '')}" data-tl-title="${esc(f.page || '')}"`)).join('')
        || '<p class="empty">Noch kein Feedback.</p>'}
    </div>
  </main>`;
}
function viewFeedbackEdit(id) {
  const f = id ? feedbackList().find(x => x.id === id) : null;
  if (id && !f) return notFound();
  if (!fbForm || fbForm.key !== location.hash) {
    fbForm = { key: location.hash, id, text: f ? fbText(f) : '', page: f?.page || ui.fbFrom?.page || 'Startseite' };
    fbForm.snap = fbForm.text;
  }
  const when = f ? `${fmtDate(toTs(f.date))}, ${f.time}` : 'jetzt';
  return `${header(id ? 'Feedback bearbeiten' : 'Neues Feedback', { back: '#/fb', fb: false, guard: true })}
  <main class="form">
    <p class="muted fb-meta">Seite: <b>${esc(fbForm.page)}</b> · ${esc(when)}</p>
    <label class="field"><span>Beschreibung</span><textarea data-bind="fb" data-k="text" rows="8" placeholder="Was ist dir aufgefallen, was wünschst du dir?">${esc(fbForm.text)}</textarea></label>
    <div class="actions">
      <button class="btn primary" data-act="saveFb">Speichern</button>
      ${id ? '<button class="btn danger-outline" data-act="delFb">Löschen</button>' : ''}
    </div>
  </main>`;
}

// =====================================================================
// Fotos & Videos (IndexedDB, Hauptbild pro Eintrag)
// =====================================================================
const photoURLs = new Map();
function getPhotoURL(n) {
  if (!n) return Promise.resolve(null);
  if (!photoURLs.has(n)) {
    photoURLs.set(n, (async () => {
      const b = await idb.get('photo:' + n);
      if (!b) { photoURLs.delete(n); return null; }
      return URL.createObjectURL(b);
    })());
  }
  return photoURLs.get(n);
}
function loadPhotos(root = document) {
  $$('[data-photo]', root).forEach(el => {
    getPhotoURL(el.dataset.photo).then(u => { if (u) { el.style.backgroundImage = `url("${u}")`; el.classList.add('has-img'); } });
  });
}
function compressImage(file, max = 1600, q = 0.82) {
  return new Promise((res, rej) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const s = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas');
      c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      c.toBlob(b => b ? res(b) : rej(new Error('Bild konnte nicht verarbeitet werden')), 'image/jpeg', q);
    };
    img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('Bild konnte nicht geladen werden')); };
    img.src = url;
  });
}

const galCache = new Map();
function galList(entryId) {
  if (!galCache.has(entryId)) {
    galCache.set(entryId, (async () => (await idb.get('gal:' + entryId)) || [])());
  }
  return galCache.get(entryId);
}
async function galSave(entryId, list) { galCache.set(entryId, Promise.resolve(list)); await idb.set('gal:' + entryId, list); }
function forgetMedia(n) {
  const p = photoURLs.get(n);
  if (p) p.then(u => u && URL.revokeObjectURL(u));
  photoURLs.delete(n);
  idb.del('photo:' + n);
}
async function discardGallery(entryId) {
  const list = await galList(entryId);
  list.forEach(m => forgetMedia(m.n));
  galCache.delete(entryId);
  await idb.del('gal:' + entryId);
}
function curTitlePhoto(entryId) {
  if (form && form.id === entryId) return form.photo || '';
  return entryById(entryId)?.photo || '';
}
function setTitlePhoto(entryId, n) {
  if (form && form.id === entryId) form.photo = n;
  const e = entryById(entryId);
  if (e && e.photo !== n) { e.photo = n; saveEntries(); }
}
const isVideoFile = f => /^video\//.test(f.type) || /\.(mov|mp4|m4v|webm|3gp)$/i.test(f.name || '');

async function addMedia(entryId, files) {
  const list = [...await galList(entryId)];
  let firstImg = null, failed = 0;
  for (const file of files) {
    const vid = isVideoFile(file);
    try {
      const blob = vid ? file : await compressImage(file, 1600, 0.82);
      const ext = vid ? ((file.name || '').split('.').pop() || 'mp4').toLowerCase() : 'jpg';
      const n = `${entryId}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}.${ext}`;
      await idb.set('photo:' + n, blob);
      list.push({ n, kind: vid ? 'video' : 'image', t: Date.now() });
      if (!vid && !firstImg) firstImg = n;
    } catch { failed++; }
  }
  await galSave(entryId, list);
  if (form && form.id === entryId) form.mediaAdded = true;
  if (firstImg && !curTitlePhoto(entryId)) setTitlePhoto(entryId, firstImg);
  if (failed) alert(`${failed} Datei(en) konnten nicht gespeichert werden.`);
}

function galSection(entryId) {
  afterRender.push(() => fillGallery(entryId));
  return `<section class="gallery card-flat">
    <div class="gal-head"><h3>Fotos &amp; Videos</h3><span class="muted" id="galcount"></span></div>
    <div class="gal-grid" id="gal" data-eid="${esc(entryId)}"></div>
    <div class="photo-btns">
      <label class="btn">Aufnehmen<input type="file" accept="image/*,video/*" capture="environment" data-bind="media" data-eid="${esc(entryId)}" hidden></label>
      <label class="btn">Hochladen<input type="file" accept="image/*,video/*" multiple data-bind="media" data-eid="${esc(entryId)}" hidden></label>
    </div>
  </section>`;
}
async function fillGallery(entryId) {
  const el = $('#gal');
  if (!el || el.dataset.eid !== entryId) return;
  const list = await galList(entryId);
  const title = curTitlePhoto(entryId);
  el.innerHTML = list.length ? list.map((m, i) => `<button class="gal-item ${m.n === title ? 'is-title' : ''}" data-act="openMedia" data-eid="${esc(entryId)}" data-i="${i}" aria-label="${m.kind === 'video' ? 'Video' : 'Foto'} ${i + 1} öffnen">
      ${m.kind === 'video' ? `<video data-vid="${esc(m.n)}" muted playsinline preload="metadata"></video><span class="gal-play">▶</span>` : `<span class="gal-img" data-photo="${esc(m.n)}"></span>`}
      ${m.n === title ? '<span class="gal-star" title="Hauptbild">★</span>' : ''}
    </button>`).join('') : '<p class="muted gal-empty">Noch keine Fotos oder Videos.</p>';
  const c = $('#galcount'); if (c) c.textContent = list.length ? String(list.length) : '';
  loadPhotos(el);
  $$('[data-vid]', el).forEach(v => getPhotoURL(v.dataset.vid).then(u => { if (u) v.src = u + '#t=0.1'; }));
}

let viewer = null;
async function renderViewer() {
  let host = $('#viewer');
  if (!viewer) { if (host) host.remove(); document.body.classList.remove('viewer-open'); return; }
  const list = await galList(viewer.eid);
  if (!list.length) { viewer = null; return renderViewer(); }
  viewer.i = (viewer.i + list.length) % list.length;
  const m = list[viewer.i];
  const url = await getPhotoURL(m.n);
  const isTitle = m.n === curTitlePhoto(viewer.eid);
  if (!host) {
    host = document.createElement('div');
    host.id = 'viewer'; host.className = 'viewer';
    host.setAttribute('role', 'dialog'); host.setAttribute('aria-label', 'Galerie');
    document.body.appendChild(host);
  }
  document.body.classList.add('viewer-open');
  host.innerHTML = `<div class="viewer-top"><span>${viewer.i + 1} / ${list.length}</span><button class="icon-btn" data-act="closeMedia" aria-label="Schließen">✕</button></div>
    <div class="viewer-media">
      ${!url ? '<p class="muted">Datei nicht gefunden.</p>' : m.kind === 'video' ? `<video src="${url}" controls playsinline></video>` : `<img src="${url}" alt="">`}
      ${list.length > 1 ? '<button class="viewer-nav prev" data-act="navMedia" data-d="-1" aria-label="Vorheriges">‹</button><button class="viewer-nav next" data-act="navMedia" data-d="1" aria-label="Nächstes">›</button>' : ''}
    </div>
    <div class="viewer-bar">
      ${m.kind === 'image' ? (isTitle ? '<span class="viewer-tag">★ Hauptbild</span>' : '<button class="btn primary" data-act="titleMedia">★ Als Hauptbild</button>') : ''}
      <button class="btn danger-outline" data-act="delMedia">Löschen</button>
    </div>`;
}

let swipeX = null;
document.addEventListener('touchstart', e => { swipeX = viewer && e.touches.length === 1 && !e.target.closest('video') ? e.touches[0].clientX : null; }, { passive: true });
document.addEventListener('touchend', e => {
  if (swipeX == null || !viewer) return;
  const dx = e.changedTouches[0].clientX - swipeX; swipeX = null;
  if (Math.abs(dx) > 50) { viewer.i += dx < 0 ? 1 : -1; renderViewer(); }
});
document.addEventListener('keydown', e => {
  if (!viewer) return;
  if (e.key === 'Escape') { viewer = null; renderViewer(); }
  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { viewer.i += e.key === 'ArrowRight' ? 1 : -1; renderViewer(); }
});

// =====================================================================
// Routing & Kopfzeile
// =====================================================================
function route() {
  const h = location.hash.replace(/^#\/?/, '');
  const [path, qs] = h.split('?');
  return { parts: path.split('/').filter(Boolean), q: new URLSearchParams(qs || '') };
}
const go = h => { location.hash = h; };

function render() {
  const app = $('#app');
  const { parts: p, q } = route();
  afterRender = [];
  let html;
  if (p[0] === 'sport' && p[1]) html = viewSport(p[1]);
  else if (p[0] === 'new-sport') html = viewNewSport();
  else if (p[0] === 'entry' && p[1] === 'new') html = viewEntryForm(null, q.get('sport'));
  else if (p[0] === 'entry' && p[1] && q.get('edit') === '1') html = viewEntryForm(p[1], null);
  else if (p[0] === 'entry' && p[1]) html = viewEntryDetail(p[1]);
  else if (p[0] === 'fb' && p[1] === 'new') html = viewFeedbackEdit(null);
  else if (p[0] === 'fb' && p[1]) html = viewFeedbackEdit(p[1]);
  else if (p[0] === 'fb') html = viewFeedbackList();
  else html = viewHome();

  if (p[0] !== 'fb' || !p[1]) fbForm = null;
  if (p[0] !== 'entry') form = null;
  if (p[0] !== 'new-sport') sportBuilder = null;
  openSwipe = null; sw = null;

  if (p[0] !== 'sport') ui.convTable = null;
  if (!form) ui.avaPick = false;
  app.innerHTML = html + (ui.addPicker ? viewAddPicker() : '') + (ui.convTable ? viewConvTable() : '') + (ui.avaPick ? viewAvaPicker() : '') + (ui.sync ? viewSync() : '') + (ui.help ? viewHelp() : '');
  loadPhotos(app);
  if (ui.help) afterRender.push(showVersion);
  afterRender.forEach(fn => fn());
  tlList = null;
  updateTimeline();
}

function header(title, { back, right = '', fb = true, rename = '', guard = false } = {}) {
  const h1 = rename && ui.rename === rename
    ? `<input class="rename-in" data-rename-in="${esc(rename)}" value="${esc(title)}" enterkeyhint="done" aria-label="Neuer Name">`
    : `<h1 ${rename ? `data-rename="${esc(rename)}" title="Doppeltippen zum Umbenennen"` : ''}>${esc(title)}</h1>`;
  if (rename && ui.rename === rename) afterRender.push(() => { const i = $('.rename-in'); if (i) { i.focus(); i.select(); } });
  return `<header class="top">
    ${back ? `<a class="icon-btn" href="${back}" ${guard ? `data-act="leave" data-href="${back}"` : ''} aria-label="Zurück">‹</a>` : ''}
    ${h1}${right}
    <span class="hbtns"><button class="hbtn help-btn" data-act="openHelp" title="Helpcenter" aria-label="Helpcenter zu dieser Seite"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="2"/><path d="M12 7v6.5" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/><circle cx="12" cy="16.8" r="1.3" fill="currentColor"/></svg></button>${fb ? '<button class="hbtn fb-btn" data-act="openFb" title="Feedback" aria-label="Feedback geben"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M4 5h16v11H9l-4 4v-4H4z" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg></button>' : ''}${saveBadge()}</span>
  </header>`;
}

const thumb = (photo, letter) => `<span class="thumb" ${photo ? `data-photo="${esc(photo)}"` : ''}><span>${esc((letter || '?').toUpperCase())}</span></span>`;
const swipeWrap = (inner, kind, attrs = '', label = 'Löschen') =>
  `<div class="swipe" data-kind="${kind}" ${attrs}><button class="swipe-del" data-act="swipeDel" tabindex="-1">${label}</button>${inner}</div>`;
const notFound = () => `${header('Nicht gefunden', { back: '#/' })}<main><p class="empty">Diese Tour existiert nicht mehr.</p></main>`;

// =====================================================================
// Startseite
// =====================================================================
function entryRowHTML(e, showSportTag = true) {
  const sp = sportById(e.sportId);
  const title = entryTitle(e, sp);
  const right = entrySummaryRight(e, sp);
  const tags = [
    ...(showSportTag && sp ? [`<small class="tag accent">${esc(sp.name)}</small>`] : []),
    ...(e.tags || []).map(t => `<small class="tag">${esc(t)}</small>`),
  ].join('');
  return swipeWrap(
    `<a class="row" href="#/entry/${esc(e.id)}">
      ${thumb(e.photo, sp?.name?.[0] || title[0])}
      <span class="row-name"><span>${esc(title)}</span>${tags}<span class="row-sub">${fmtDateISO(e.date)}${e.data?.partner ? ` · ${esc(e.data.partner)}` : ''}</span></span>
      ${right ? `<span class="row-right">${esc(right)}</span>` : ''}
      <span class="chev">›</span>
    </a>`,
    'entry',
    `data-id="${esc(e.id)}" data-tl-key="${esc(e.date || '')}" data-tl-title="${esc(title)}"`
  );
}

function homeSportsHTML() {
  const q = ui.homeSportSearch.trim().toLowerCase();
  // alphabetisch, damit die Zeitleiste nach Anfangsbuchstabe springen kann
  const list = state.sports.filter(s => s.name.toLowerCase().includes(q)).sort((a, b) => a.name.localeCompare(b.name, 'de'));
  if (!list.length) return `<p class="empty">${state.sports.length ? 'Keine Sportart gefunden.' : 'Noch keine Sportarten.'}</p>`;
  return list.map(sp => {
    const cnt = state.entries.filter(e => e.sportId === sp.id).length;
    const sc = activeScale(sp);
    const scLabel = sc ? (SCALES.FAMILIES[sp.scaleFamily]?.scales.find(x => x.key === sc)?.short || '') : '';
    return swipeWrap(
      `<a class="row" href="#/sport/${esc(sp.id)}">
        ${thumb('', sp.name[0])}
        <span class="row-name"><span>${esc(sp.name)}</span>${scLabel ? `<small class="tag">${esc(scLabel)}</small>` : ''}</span>
        <span class="row-right">${cnt} ${cnt === 1 ? 'Tour' : 'Touren'}</span>
        <span class="chev">›</span>
      </a>`,
      'sport',
      `data-id="${esc(sp.id)}" data-tl-key="${esc(sp.name)}" data-tl-title="${esc(sp.name)}"`
    );
  }).join('');
}

function viewHome() {
  const sorted = [...state.entries].sort(sortEntriesDesc);
  const previewCount = 3;
  const visible = ui.recentExpanded ? sorted : sorted.slice(0, previewCount);
  const more = sorted.length - previewCount;
  return `${header('Tourenbuch')}
  <main>
    <button class="btn primary top-cta" data-act="openAddPicker">Tour hinzufügen</button>

    <section>
      <h2>Letzte Touren</h2>
      <div id="recentlist" data-tl="date">${visible.length ? visible.map(e => entryRowHTML(e, true)).join('') : '<p class="empty">Noch keine Touren.</p>'}</div>
      ${more > 0 ? `<button class="btn subtle" data-act="toggleRecent">${ui.recentExpanded ? 'Weniger anzeigen' : `Alle ${sorted.length} Touren anzeigen`}</button>` : ''}
    </section>

    <section>
      <h2>Sportarten</h2>
      ${state.sports.length > 8 ? `<input class="search" type="search" placeholder="Sportart suchen…" data-bind="homeSportSearch" value="${esc(ui.homeSportSearch)}">` : ''}
      <div id="sportlist" data-tl="alpha">${homeSportsHTML()}</div>
      <a class="btn add" href="#/new-sport">+ Sportart</a>
    </section>
  </main>`;
}

// Umrechnungstabelle aller Skalen einer Familie (Klettern: UIAA/Franz./YDS/Norw., Bouldern: Fb/V)
function viewConvTable() {
  const sp = sportById(ui.convTable);
  const fam = sp && SCALES.FAMILIES[sp.scaleFamily];
  if (!fam) return '';
  const sc = activeScale(sp);
  return `<div class="backdrop" data-act="closeConv"></div>
  <div class="sheet conv-sheet" role="dialog" aria-label="Umrechnungstabelle">
    <div class="sheet-head"><h3>Umrechnung</h3><button class="icon-btn" data-act="closeConv" aria-label="Schließen">✕</button></div>
    <div class="conv-wrap"><table class="conv">
      <thead><tr>${fam.scales.map(s => `<th class="${s.key === sc ? 'on' : ''}">${esc(s.short)}</th>`).join('')}</tr></thead>
      <tbody>${fam.ladder.map(r => `<tr>${fam.scales.map(s => `<td class="${s.key === sc ? 'on' : ''}">${esc(r[s.key] || '')}</td>`).join('')}</tr>`).join('')}</tbody>
    </table></div>
  </div>`;
}

function viewAddPicker() {
  return `<div class="backdrop" data-act="closeAddPicker"></div>
  <div class="sheet" role="dialog" aria-label="Sportart wählen">
    <div class="sheet-head"><h3>Tour hinzufügen</h3><button class="icon-btn" data-act="closeAddPicker" aria-label="Schließen">✕</button></div>
    <div class="sheet-list">
      ${state.sports.map(sp => `<button class="row" data-act="pickSport" data-id="${esc(sp.id)}">
        ${thumb('', sp.name[0])}
        <span class="row-name">${esc(sp.name)}</span>
        <span class="chev">›</span>
      </button>`).join('')}
    </div>
    <a class="btn add" href="#/new-sport">+ Neue Sportart</a>
  </div>`;
}

// =====================================================================
// Sportart-Seite (Highlights, Skalenwahl, Filter, Diagramm, Liste)
// =====================================================================
function sportHighlightsHTML(sport, list) {
  const tile = (label, val, sub = '') => `<div class="hl"><span class="hl-label">${esc(label)}</span><b class="hl-val">${esc(val)}</b>${sub ? `<small class="muted">${esc(sub)}</small>` : ''}</div>`;
  const tiles = [];
  if (sport.kind === 'routes') {
    const totalRoutes = list.reduce((a, e) => a + (e.routes || []).length, 0);
    const bestTile = (label, best) => tile(label, best ? best.grade : '–', best ? `${best.route.name || entryTitle(best.entry, sport)} · ${fmtDateShort(toTs(best.entry.date))}` : '');
    // Schwerste Route: alle Routen außer Toprope und außer Indoor-Touren
    const outdoor = list.filter(e => !(e.tags || []).includes('Indoor'));
    tiles.push(bestTile('Schwerste Route', hardestRouteOf(outdoor, sport, [], [], true)));
    tiles.push(tile('Routen', String(totalRoutes), `${list.length} ${list.length === 1 ? 'Tour' : 'Touren'}`));
    // Schwerste Route je Disziplin und beste je Begehungsart (nur mit Daten)
    const tags = [...new Set([...(sport.tags || []), ...list.flatMap(e => e.tags || [])])];
    // je Disziplin (auch Indoor): alle Routen außer Toprope
    const tagTiles = tags.map(t => [t, hardestRouteOf(list, sport, [t], [], true)]).filter(([, b]) => b).map(([t, b]) => bestTile(t, b));
    const styleTiles = (sport.styles || []).map(s => [s, hardestRouteOf(list, sport, [], [s])]).filter(([, b]) => b).map(([s, b]) => bestTile(s, b));
    const group = (title, arr) => arr.length ? `<div class="hl-group">${esc(title)}</div><div class="highlights">${arr.join('')}</div>` : '';
    return `<div class="highlights">${tiles.join('')}</div>
      ${group(tags.length ? `Schwerste je ${tagsLabel(sport)}` : '', tagTiles)}
      ${group('Schwerste je Begehungsart', styleTiles)}`;
  }

  // Touren-Sportarten + eigene Sportarten
  const hasGradeField = sportHasChart(sport);
  if (hasGradeField) {
    const gf = (sport.fields || []).find(f => f.type === 'grade');
    const sc = activeScale(sport);
    let best = null;
    for (const e of list) {
      const raw = e.data?.[gf.key];
      if (!raw) continue;
      const idx = SCALES.indexOf(raw, e.data?.[`${gf.key}_scale`] || sc);
      if (idx != null && (!best || idx > best.idx)) best = { idx, grade: SCALES.convert(raw, e.data?.[`${gf.key}_scale`] || sc, sc), e };
    }
    tiles.push(tile('Schwerste Tour', best ? best.grade : '–', best ? `${entryTitle(best.e, sport)} · ${fmtDateISO(best.e.date)}` : ''));
  }

  let maxH = null, sumHm = 0, hmCount = 0;
  for (const e of list) {
    const h = parseNum(e.data?.hoehe);
    if (h != null && (!maxH || h > maxH.h)) maxH = { h, e };
    const hm = parseNum(e.data?.hm);
    if (hm != null) { sumHm += hm; hmCount++; }
  }
  tiles.push(tile('Touren', String(list.length), list.length ? `zuletzt ${fmtDateISO(list[0].date)}` : ''));
  if (maxH) tiles.push(tile('Höchster Gipfel', `${fmtNum(maxH.h)} m`, entryTitle(maxH.e, sport)));
  if (hmCount) tiles.push(tile('Höhenmeter', `${fmtNum(sumHm)} hm`, `${hmCount} ${hmCount === 1 ? 'Tour' : 'Touren'} mit Angabe`));
  return `<div class="highlights">${tiles.join('')}</div>`;
}

function sportHasChart(sport) {
  if (!sport) return false;
  if (sport.showChart && sport.scaleFamily) return true;
  return !!(sport.scaleFamily && (sport.fields || []).some(f => f.type === 'grade'));
}

function viewSport(sportId) {
  const sp = sportById(sportId);
  if (!sp) return notFound();
  if (ui.activeSportId !== sportId) {
    ui.activeSportId = sportId;
    ui.filterTags = [];
    ui.filterStyles = [];
    ui.sportSearch = '';
  }
  const all = entriesOfSport(sportId);
  const q = ui.sportSearch.trim().toLowerCase();
  const filteredList = all.filter(e => {
    if (ui.filterTags.length && !(e.tags || []).some(t => ui.filterTags.includes(t))) return false;
    if (ui.filterStyles.length && sp.kind === 'routes' && !(e.routes || []).some(r => hasStyle(r, ui.filterStyles))) return false;
    if (q) {
      const txt = [entryTitle(e, sp), e.data?.land, e.data?.partner, e.data?.bemerkung, ...(e.routes || []).map(r => r.name)].join(' ').toLowerCase();
      if (!txt.includes(q)) return false;
    }
    return true;
  });

  const fam = sp.scaleFamily ? SCALES.FAMILIES[sp.scaleFamily] : null;
  const sc = activeScale(sp);
  const hasChart = sportHasChart(sp);
  const allTags = [...new Set([...(sp.tags || []), ...all.flatMap(e => e.tags || [])])];
  const allStyles = sp.styles || [];

  if (hasChart) afterRender.push(() => drawSportChart(sp, all));

  return `${header(sp.name, { back: '#/', rename: `sport:${sp.id}` })}
  <main>
    <a class="btn primary top-cta" href="#/entry/new?sport=${esc(sp.id)}">+ Tour</a>

    ${sportHighlightsHTML(sp, all)}

    ${hasChart ? `<section class="charts">
      ${fam && fam.scales.length > 1 ? `
        <div class="filter-label label-row">Schwierigkeitsskala<button type="button" class="link-btn" data-act="openConv" data-sp="${esc(sp.id)}">Umrechnung</button></div>
        <div class="seg-switch" role="group" aria-label="Schwierigkeitsskala">
          ${fam.scales.map(s => `<button class="${sc === s.key ? 'on' : ''}" data-act="setScale" data-sp="${esc(sp.id)}" data-sc="${esc(s.key)}">${esc(s.short)}</button>`).join('')}
        </div>` : ''}

      ${allTags.length ? `
        <div class="filter-label">Disziplin</div>
        <div class="ranges" role="group" aria-label="Disziplin filtern">
          <button class="chip ${!ui.filterTags.length ? 'on' : ''}" data-act="filterTag" data-v="">Alle</button>
          ${allTags.map(t => `<button class="chip ${ui.filterTags.includes(t) ? 'on' : ''}" data-act="filterTag" data-v="${esc(t)}">${esc(t)}</button>`).join('')}
        </div>` : ''}

      ${allStyles.length ? `
        <div class="filter-label">Begehungsart</div>
        <div class="ranges" role="group" aria-label="Begehungsart filtern">
          <button class="chip ${!ui.filterStyles.length ? 'on' : ''}" data-act="filterStyle" data-v="">Alle</button>
          ${allStyles.map(st => `<button class="chip ${ui.filterStyles.includes(st) ? 'on' : ''}" data-act="filterStyle" data-v="${esc(st)}">${esc(st)}</button>`).join('')}
        </div>` : ''}

      ${sp.kind === 'routes' ? `
        <div class="seg-switch chart-switch" role="group" aria-label="Diagramm">
          <button class="${ui.chartMode !== 'count' ? 'on' : ''}" data-act="chartMode" data-m="max">Schwerste Route</button>
          <button class="${ui.chartMode === 'count' ? 'on' : ''}" data-act="chartMode" data-m="count">Routen gesamt</button>
        </div>` : ''}
      <div class="chart" id="chart1"></div>

      <div class="range-slider">
        <div class="filter-label">Zeitraum: <b id="rangeLbl">${rangeLabel()}</b></div>
        <input type="range" min="0" max="${RANGE_STEPS.length - 1}" step="1" value="${Math.max(0, RANGE_STEPS.indexOf(ui.range))}" data-bind="rangeSlide" data-sp="${esc(sp.id)}" aria-label="Zeitraum">
        <div class="range-ends"><span>Gesamt</span><span>1 Monat</span></div>
      </div>
    </section>` : ''}

    <section>
      <h2>Touren (${filteredList.length})</h2>
      ${all.length > 6 ? `<input class="search" type="search" placeholder="Suchen…" data-bind="sportSearch" value="${esc(ui.sportSearch)}">` : ''}
      <div id="entrylist" data-tl="date">${entryListHTML(filteredList, all)}</div>
    </section>
  </main>`;
}
function entryListHTML(list, all) {
  return list.length ? list.map(e => entryRowHTML(e, false)).join('') : `<p class="empty">${all.length ? 'Keine Treffer für diese Auswahl.' : 'Noch keine Touren.'}</p>`;
}

// =====================================================================
// Zeitleiste links an langen Listen (für Linkshänder), auf allen Seiten:
// Eine Liste mit data-tl="date" (Zeilen mit data-tl-key = ISO-Datum) oder data-tl="alpha"
// (data-tl-key = Name) bekommt ab 8 Zeilen die Leiste. Griff ziehen springt durch die Liste,
// Monat/Datum bzw. Anfangsbuchstabe erscheint groß in der Bildschirmmitte. Antippen der Leiste springt direkt.
// =====================================================================
const TL_MIN = 8;
let tlState = null, tlList = null;
const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const tlRows = list => list ? [...list.children].filter(x => x.dataset.tlKey !== undefined) : [];
const tlMark = (list, key) => list.dataset.tl === 'date' ? (key || '').slice(0, 4) : (key || '?').trim().charAt(0).toUpperCase();

function ensureTimeline() {
  if (!$('#tl')) document.body.insertAdjacentHTML('beforeend', `<div class="tl" id="tl" aria-hidden="true">
    <div class="tl-track"></div><div class="tl-years"></div><div class="tl-thumb"></div>
  </div><div class="tl-bubble" id="tlBubble" hidden></div>`);
  return $('#tl');
}

// Welche lange Liste steht gerade am meisten im Bild?
function activeTlList() {
  const headBottom = $('header.top')?.getBoundingClientRect().bottom || 60;
  let best = null, bestH = 140;
  for (const l of $$('[data-tl]')) {
    if (tlRows(l).length < TL_MIN) continue;
    const r = l.getBoundingClientRect();
    const h = Math.min(innerHeight - 16, r.bottom) - Math.max(headBottom + 8, r.top);
    if (h > bestH) { best = l; bestH = h; }
  }
  return best;
}

function updateTimeline() {
  const tl = ensureTimeline();
  $$('[data-tl]').forEach(l => l.classList.toggle('with-tl', tlRows(l).length >= TL_MIN));
  if (tlState?.active) return;
  const list = activeTlList();
  tl.classList.toggle('visible', !!list);
  if (!list) { tlList = null; return; }
  if (list !== tlList || list.dataset.tlSig !== String(tlRows(list).length)) {
    tlList = list;
    list.dataset.tlSig = String(tlRows(list).length);
    // Marken: Jahre bzw. Anfangsbuchstaben an der Stelle ihrer ersten Zeile
    const rows = tlRows(list), n = rows.length, seen = new Set(), marks = [];
    rows.forEach((row, i) => {
      const k = tlMark(list, row.dataset.tlKey);
      if (k && !seen.has(k)) { seen.add(k); marks.push({ k, f: n > 1 ? i / (n - 1) : 0 }); }
    });
    let last = -1;
    $('.tl-years', tl).innerHTML = marks.filter(m => { if (m.f - last < 0.06) return false; last = m.f; return true; })
      .map(m => `<span style="top:${(m.f * 100).toFixed(1)}%">${esc(m.k)}</span>`).join('');
    tl.classList.toggle('alpha', list.dataset.tl === 'alpha');
  }
  const r = list.getBoundingClientRect();
  const headBottom = $('header.top')?.getBoundingClientRect().bottom || 60;
  const top = Math.max(headBottom + 8, r.top), bottom = Math.min(innerHeight - 16, r.bottom);
  tl.style.top = `${top}px`;
  tl.style.bottom = `${innerHeight - bottom}px`;
  // Griff an die Zeile in der Bildschirmmitte
  const rows = tlRows(list), mid = innerHeight / 2;
  let i = rows.findIndex(row => row.getBoundingClientRect().bottom >= mid);
  if (i < 0) i = rows.length - 1;
  setThumb(rows.length > 1 ? i / (rows.length - 1) : 0);
}
function setThumb(f) {
  const th = $('#tl .tl-thumb'); if (th) th.style.top = `${(f * 100).toFixed(2)}%`;
}
window.addEventListener('scroll', () => { if (!tlState?.active) updateTimeline(); }, { passive: true });
window.addEventListener('resize', () => updateTimeline());

function timelinePick(y) {
  const tl = $('#tl'), list = tlList, rows = tlRows(list);
  if (!rows.length) return;
  const r = $('.tl-track', tl).getBoundingClientRect();
  if (!(r.height > 0)) return;
  const f = Math.min(1, Math.max(0, (y - r.top) / r.height));
  const i = Math.round(f * (rows.length - 1)), row = rows[i];
  if (!row) return;
  setThumb(rows.length > 1 ? i / (rows.length - 1) : 0);
  if (tlState && tlState.i !== i) {
    tlState.i = i;
    $$('.tl-hit').forEach(x => x.classList.remove('tl-hit'));
    row.classList.add('tl-hit');
    const rr = row.getBoundingClientRect();
    window.scrollTo(0, window.scrollY + rr.top - innerHeight / 2 + rr.height / 2);
  }
  const key = row.dataset.tlKey, title = esc(row.dataset.tlTitle || '');
  const b = $('#tlBubble');
  if (list.dataset.tl === 'date' && key) {
    const d = new Date(toTs(key));
    b.innerHTML = `<b>${MONTHS[d.getMonth()]} ${d.getFullYear()}</b><span>${fmtDate(d.getTime())}${title ? ` · ${title}` : ''}</span>`;
  } else {
    b.innerHTML = `<b class="tl-letter">${esc(tlMark(list, key))}</b><span>${title}</span>`;
  }
  b.style.top = `${Math.min(innerHeight - 60, Math.max(90, y))}px`;
  b.hidden = false;
}
const tlClear = ms => setTimeout(() => {
  if (tlState) return;
  const b = $('#tlBubble'); if (b) b.hidden = true;
  $$('.tl-hit').forEach(x => x.classList.remove('tl-hit'));
}, ms);

// Griff anfassen: sofort aktiv
document.addEventListener('pointerdown', ev => {
  const th = ev.target.closest?.('#tl.visible .tl-thumb'); if (!th || !tlList) return;
  ev.preventDefault();
  tlState = { id: ev.pointerId, active: true, i: -1 };
  try { th.setPointerCapture(ev.pointerId); } catch {}
  $('#tl').classList.add('active');
  timelinePick(ev.clientY);
});
document.addEventListener('pointermove', ev => {
  if (!tlState?.active || ev.pointerId !== tlState.id) return;
  timelinePick(ev.clientY);
});
const tlEnd = ev => {
  if (!tlState || ev.pointerId !== tlState.id) return;
  tlState = null;
  $('#tl')?.classList.remove('active');
  $('#tlBubble').hidden = true;
  tlClear(700);
  updateTimeline();
};
document.addEventListener('pointerup', tlEnd);
document.addEventListener('pointercancel', tlEnd);
// Antippen der Leiste: direkt an diese Stelle springen
document.addEventListener('click', ev => {
  if (!ev.target.closest?.('#tl.visible') || ev.target.closest('.tl-thumb') || !tlList) return;
  tlState = { id: -1, active: false, i: -1 };
  timelinePick(ev.clientY);
  tlState = null;
  tlClear(900);
});

// =====================================================================
// Schwierigkeits-Diagramm (SVG)
// =====================================================================
// Schieberegler für den Zeitraum: links „Gesamt“, rechts der letzte Monat (Werte in Monaten)
const RANGE_STEPS = ['all', 60, 48, 36, 24, 18, 12, 9, 6, 3, 2, 1];
function rangeLabel(r = ui.range) {
  if (r === 'all' || !RANGE_STEPS.includes(r)) return 'Gesamt';
  if (r === 1) return 'letzter Monat';
  if (r < 12) return `letzte ${r} Monate`;
  if (r === 12) return 'letztes Jahr';
  return `letzte ${String(r / 12).replace('.', ',')} Jahre`;
}
// Sichtbarer Zeitraum des Diagramms
function chartWindow(entries, sp) {
  // Touren liegen auf 12:00 Uhr – heute also bis Tagesende einbeziehen
  const now = Math.max(Date.now(), toTs(isoToday()));
  const months = typeof ui.range === 'number' ? ui.range : null;
  const ts = entries.map(e => toTs(e.date));
  const first = Math.min(toTs(sp.created || isoToday()), ...ts, now - 864e5);
  if (!months) return { from: first, to: now };
  const d = new Date(now); d.setMonth(d.getMonth() - months);
  return { from: d.getTime(), to: now };
}

// Hauptgrade für die Y-Achse: UIAA/Norw. nur ganze Zahlen, Franz. „6a/7a“, YDS „5.9/5.10a“, Fb „6A/7A“
const MAJOR_GRADE = {
  uiaa: /^\d+$/, nor: /^\d+$/, fr: /^\d+a$/, yds: /^5\.(\d|1\da)$/, fb: /^(\d|\dA)$/, v: /^V(\d*[02468]|B)$/, wi: /^WI\d$/,
};
function majorTicks(fam, sc, lo, hi) {
  const re = MAJOR_GRADE[sc];
  const seen = new Set(), out = [];
  fam.ladder.forEach((row, i) => {
    const lbl = row[sc];
    if (!lbl || seen.has(lbl)) return;
    seen.add(lbl);
    if (!re || re.test(lbl)) out.push({ idx: i, lbl });
  });
  // Bereich auf den nächsten Hauptgrad unter- bzw. oberhalb der Daten erweitern
  const below = [...out].reverse().find(t => t.idx <= lo) || out[0];
  const above = out.find(t => t.idx >= hi) || out[out.length - 1];
  let ticks = out.filter(t => t.idx >= below.idx && t.idx <= above.idx);
  if (ticks.length < 2) ticks = out.filter(t => t.idx >= below.idx).slice(0, 2);
  return ticks;
}

// Routen gesamt: aufsummierte Anzahl gekletterter Routen im gewählten Zeitraum (gleiche Filter)
function drawCountChart(sp, entries, el) {
  const { from, to } = chartWindow(entries, sp);
  const head = `<div class="chart-head"><h3>Routen gesamt</h3></div>`;
  const byDay = new Map();
  for (const e of entries) {
    const t = toTs(e.date);
    if (t < from || t > to) continue;
    const n = matchingRoutes(e, sp, ui.filterTags, ui.filterStyles, !ui.filterStyles.length).length;
    if (!n) continue;
    const d = byDay.get(t) || { t, n: 0, entries: [] };
    d.n += n; d.entries.push(e); byDay.set(t, d);
  }
  const days = [...byDay.values()].sort((a, b) => a.t - b.t);
  if (!days.length) { el.innerHTML = `${head}<div class="chart-empty">Keine Routen in dieser Auswahl</div>`; return; }
  let sum = 0;
  for (const d of days) { sum += d.n; d.sum = sum; }

  // runde Schritte für die Y-Achse (1, 2, 5, 10, 20, 50 …)
  const raw = sum / 4, mag = 10 ** Math.floor(Math.log10(Math.max(1, raw)));
  const stepY = [1, 2, 5, 10].map(k => k * mag).find(s => s >= raw) || mag * 10;
  const maxY = Math.max(stepY, Math.ceil(sum / stepY) * stepY);

  const W = Math.max(280, el.clientWidth), H = 220, m = { l: 40, r: 14, t: 16, b: 26 };
  const iw = W - m.l - m.r, ih = H - m.t - m.b;
  const x = t => m.l + (to === from ? iw / 2 : (t - from) / (to - from) * iw);
  const y = v => m.t + ih - (v / maxY) * ih;
  let svg = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" role="img" aria-label="Routen gesamt">`;
  for (let v = 0; v <= maxY; v += stepY) {
    svg += `<line class="grid" x1="${m.l}" x2="${W - m.r}" y1="${y(v).toFixed(1)}" y2="${y(v).toFixed(1)}"/><text class="tick" x="${m.l - 6}" y="${(y(v) + 4).toFixed(1)}" text-anchor="end">${v}</text>`;
  }
  const nX = W < 420 ? 3 : 5;
  for (let i = 0; i < nX; i++) {
    const t = from + (to - from) * (i / (nX - 1));
    svg += `<text class="tick" x="${x(t).toFixed(1)}" y="${H - 6}" text-anchor="${i === 0 ? 'start' : i === nX - 1 ? 'end' : 'middle'}">${fmtDateShort(t)}</text>`;
  }
  // Treppenlinie: bleibt waagerecht bis zum nächsten Klettertag
  let d = `M${x(from).toFixed(1)},${y(0).toFixed(1)}`, prev = 0;
  for (const p of days) d += `L${x(p.t).toFixed(1)},${y(prev).toFixed(1)}L${x(p.t).toFixed(1)},${y(p.sum).toFixed(1)}`, prev = p.sum;
  d += `L${x(to).toFixed(1)},${y(prev).toFixed(1)}`;
  svg += `<path class="line s1" d="${d}"/>`;
  for (const p of days) svg += `<circle class="dot s1" cx="${x(p.t).toFixed(1)}" cy="${y(p.sum).toFixed(1)}" r="3.5"/>`;
  svg += `<line class="cross" x1="0" x2="0" y1="${m.t}" y2="${m.t + ih}" visibility="hidden"/>`;
  svg += `<rect class="hit" x="${m.l - 10}" y="0" width="${iw + 20}" height="${H}"/></svg>`;
  el.innerHTML = `${head}<div class="plot">${svg}<div class="tip" hidden></div></div>`;

  const plot = $('.plot', el), tip = $('.tip', plot), cross = $('.cross', plot), hit = $('.hit', plot), svgEl = $('svg', plot);
  const show = ev => {
    const r = svgEl.getBoundingClientRect();
    const px = (ev.clientX - r.left) * (W / r.width);
    let best = days[0];
    for (const p of days) if (Math.abs(x(p.t) - px) < Math.abs(x(best.t) - px)) best = p;
    const X = x(best.t);
    cross.setAttribute('x1', X); cross.setAttribute('x2', X); cross.setAttribute('visibility', 'visible');
    tip.dataset.act = 'openEntry';
    tip.dataset.id = best.entries[0].id;
    tip.classList.add('tappable');
    tip.innerHTML = `<div class="tip-date">${fmtDate(best.t)} · ${esc(entryTitle(best.entries[0], sp))}<span class="chev">›</span></div><div><b>${best.n}</b> ${best.n === 1 ? 'Route' : 'Routen'} an diesem Tag</div><div><b>${best.sum}</b> Routen gesamt</div>`;
    tip.hidden = false;
    tip.style.left = `${Math.min(Math.max(X / W * r.width, 105), r.width - 105)}px`;
  };
  hit.addEventListener('pointerdown', show);
  hit.addEventListener('pointermove', ev => { if (ev.buttons || ev.pointerType === 'mouse') show(ev); });
}

function drawSportChart(sp, entries) {
  const el = $('#chart1');
  if (!el) return;
  const sc = activeScale(sp);
  const fam = SCALES.FAMILIES[sp.scaleFamily];
  if (!fam) { el.innerHTML = ''; return; }
  if (sp.kind === 'routes' && ui.chartMode === 'count') return drawCountChart(sp, entries, el);
  const scLabel = fam.scales.find(s => s.key === sc)?.label || sc;
  const { from, to } = chartWindow(entries, sp);
  const head = `<div class="chart-head"><h3>Schwerste Route je Tag (${esc(scLabel)})</h3></div>`;
  const pts = [];
  if (sp.kind === 'routes') {
    for (const e of entries) {
      const t = toTs(e.date);
      if (t < from || t > to) continue;
      for (const r of matchingRoutes(e, sp, ui.filterTags, ui.filterStyles, !ui.filterStyles.length)) {
        const idx = routeIndex(r, sp);
        if (idx == null) continue;
        pts.push({ t, idx, grade: routeDisplayGrade(r, sc), name: r.name || entryTitle(e, sp), style: r.style || '', entry: e });
      }
    }
  } else {
    const gf = (sp.fields || []).find(f => f.type === 'grade');
    if (gf) {
      for (const e of entries) {
        const t = toTs(e.date);
        if (t < from || t > to) continue;
        const raw = e.data?.[gf.key];
        if (!raw) continue;
        const src = e.data?.[`${gf.key}_scale`] || sc;
        const idx = SCALES.indexOf(raw, src);
        if (idx == null) continue;
        pts.push({ t, idx, grade: SCALES.convert(raw, src, sc), name: entryTitle(e, sp), style: '', entry: e });
      }
    }
  }

  if (!pts.length) {
    el.innerHTML = `${head}<div class="chart-empty">Keine bewerteten Touren in dieser Auswahl</div>`;
    return;
  }

  // Pro Datum das Maximum für die Hauptlinie bilden
  const byDay = new Map();
  for (const p of pts) {
    const arr = byDay.get(p.t) || [];
    arr.push(p);
    byDay.set(p.t, arr);
  }
  const dayTimes = [...byDay.keys()].sort((a, b) => a - b);
  const maxPts = dayTimes.map(t => {
    const arr = byDay.get(t);
    return arr.reduce((a, b) => (b.idx > a.idx ? b : a));
  });

  const ticks0 = majorTicks(fam, sc, Math.min(...pts.map(p => p.idx)), Math.max(...pts.map(p => p.idx)));
  const minIdx = ticks0[0].idx;
  const maxIdx = ticks0[ticks0.length - 1].idx;
  const span = Math.max(1, maxIdx - minIdx);

  const W = Math.max(280, el.clientWidth), H = 220, m = { l: 54, r: 14, t: 16, b: 26 };
  const iw = W - m.l - m.r, ih = H - m.t - m.b;
  const x = t => m.l + (to === from ? iw / 2 : (t - from) / (to - from) * iw);
  const y = idx => m.t + ih - ((idx - minIdx) / span) * ih;

  // Y-Achse nur mit Hauptgraden; bei vielen Graden jeden zweiten weglassen (oberster und unterster bleiben)
  let ticks = ticks0.map(t => ({ ...t, y: y(t.idx) }));
  while (ticks.length > 7) ticks = ticks.filter((t, i) => i % 2 === 0 || i === ticks.length - 1);

  let svg = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" role="img" aria-label="Schwierigkeitsverlauf">`;
  for (const tk of ticks) {
    svg += `<line class="grid" x1="${m.l}" x2="${W - m.r}" y1="${tk.y.toFixed(1)}" y2="${tk.y.toFixed(1)}"/><text class="tick" x="${m.l - 6}" y="${(tk.y + 4).toFixed(1)}" text-anchor="end">${esc(tk.lbl)}</text>`;
  }
  const nX = W < 420 ? 3 : 5;
  for (let i = 0; i < nX; i++) {
    const t = from + (to - from) * (i / (nX - 1));
    svg += `<text class="tick" x="${x(t).toFixed(1)}" y="${H - 6}" text-anchor="${i === 0 ? 'start' : i === nX - 1 ? 'end' : 'middle'}">${fmtDateShort(t)}</text>`;
  }

  // Nur die schwerste Route je Tag
  if (maxPts.length) {
    const d = maxPts.map((p, i) => `${i === 0 ? 'M' : 'L'}${x(p.t).toFixed(1)},${y(p.idx).toFixed(1)}`).join('');
    svg += `<path class="line s1" d="${d}"/>`;
    for (const p of maxPts) {
      svg += `<circle class="dot s1" cx="${x(p.t).toFixed(1)}" cy="${y(p.idx).toFixed(1)}" r="4.5"/>`;
    }
  }
  svg += `<line class="cross" x1="0" x2="0" y1="${m.t}" y2="${m.t + ih}" visibility="hidden"/>`;
  svg += `<rect class="hit" x="${m.l - 10}" y="0" width="${iw + 20}" height="${H}"/></svg>`;
  el.innerHTML = `${head}<div class="plot">${svg}<div class="tip" hidden></div></div>`;

  const plot = $('.plot', el), tip = $('.tip', plot), cross = $('.cross', plot), hit = $('.hit', plot), svgEl = $('svg', plot);
  const show = ev => {
    const r = svgEl.getBoundingClientRect();
    const px = (ev.clientX - r.left) * (W / r.width);
    let best = dayTimes[0];
    for (const t of dayTimes) if (Math.abs(x(t) - px) < Math.abs(x(best) - px)) best = t;
    const X = x(best);
    cross.setAttribute('x1', X); cross.setAttribute('x2', X); cross.setAttribute('visibility', 'visible');
    const dayRoutes = byDay.get(best).slice().sort((a, b) => b.idx - a.idx);
    const topRoute = dayRoutes[0];
    tip.dataset.act = 'openEntry';
    tip.dataset.id = topRoute.entry.id;
    tip.classList.add('tappable');
    const lines = dayRoutes.slice(0, 3).map(p =>
      `<div><b>${esc(p.grade)}</b> · ${esc(p.name)}${p.style ? ` <span class="muted">(${esc(p.style)})</span>` : ''}</div>`
    ).join('') + (dayRoutes.length > 3 ? `<div class="muted">+ ${dayRoutes.length - 3} weitere</div>` : '');
    tip.innerHTML = `<div class="tip-date">${fmtDate(best)} · ${esc(entryTitle(topRoute.entry, sp))}<span class="chev">›</span></div>${lines}`;
    tip.hidden = false;
    const left = X / W * r.width;
    tip.style.left = `${Math.min(Math.max(left, 105), r.width - 105)}px`;
  };
  hit.addEventListener('pointerdown', show);
  hit.addEventListener('pointermove', ev => { if (ev.buttons || ev.pointerType === 'mouse') show(ev); });
}

document.addEventListener('pointerdown', e => {
  if (e.target.closest?.('.plot .hit, .plot .tip')) return;
  $$('.plot .tip').forEach(t => { t.hidden = true; });
  $$('.plot .cross').forEach(c => c.setAttribute('visibility', 'hidden'));
});

// =====================================================================
// Eintrag ansehen & schnell erfassen/bearbeiten
// =====================================================================
function viewEntryDetail(entryId) {
  const e = entryById(entryId);
  if (!e) return notFound();
  const sp = sportById(e.sportId);
  if (!sp) return notFound();
  const sc = activeScale(sp);
  const d = e.data || {};
  const title = entryTitle(e, sp);

  // Direkt-Bearbeiten: Doppeltipp auf eine Box macht die ganze Box bearbeitbar ('info' oder 'routes')
  const editing = ui.inline && ui.inline.id === e.id ? ui.inline.part : null;
  if (editing && (!form || form.id !== e.id || form.key !== 'inline')) form = { ...initForm(e), key: 'inline' };
  const doneBtn = '<div class="inline-bar"><button type="button" class="btn small primary" data-act="inlineDone">✓ Fertig</button></div>';
  const dash = '<span class="kv-empty">–</span>';
  const kv = (label, valueHTML, full = false) =>
    `<div class="kv ${full ? 'full' : ''}"><span class="kv-l">${esc(label)}</span><span class="kv-v">${valueHTML}</span></div>`;

  const infoBox = editing === 'info'
    ? `<div class="card-flat inline-edit">${infoFieldsHTML(sp)}${doneBtn}</div>`
    : `<div class="card-flat editable" data-edit="info" data-eid="${esc(e.id)}"><div class="kv-grid">${[
        kv('Datum', fmtDateISO(e.date)),
        ...(showTagsFor(sp) ? [kv(tagsLabel(sp), (e.tags || []).length ? e.tags.map(t => `<span class="tag">${esc(t)}</span>`).join(' ') : dash, true)] : []),
        ...(sp.fields || []).map(f => {
          let v = d[f.key];
          if (v == null || v === '') return kv(fieldLabel(f), dash, f.type === 'textarea');
          if (f.type === 'number') v = fmtNum(v);
          if (f.type === 'grade') v = SCALES.convert(v, d[`${f.key}_scale`] || sc, sc);
          if (f.type === 'avaregion') v = avaName(v);
          return kv(fieldLabel(f), esc(v), f.type === 'textarea');
        }),
      ].join('')}</div></div>`;

  const routesBox = sp.kind !== 'routes' ? '' : editing === 'routes'
    ? `<div class="card-flat inline-edit">${routesEditorHTML(sp)}${doneBtn}</div>`
    : `<div class="routes-view-list editable" data-edit="routes" data-eid="${esc(e.id)}">
        ${(e.routes || []).length ? e.routes.map(r => `<div class="route-view">
            <span class="rv-grade">${esc(routeDisplayGrade(r, sc) || '–')}</span>
            <span class="rv-name">${esc(r.name || 'Ohne Namen')}</span>
            <span class="rv-styles">${styleList(r).map(s => `<span class="tag">${esc(s)}</span>`).join('')}</span>
          </div>`).join('') : '<p class="empty">Keine Routen eingetragen.</p>'}
      </div>`;

  return `${header(title, { back: `#/sport/${esc(sp.id)}` })}
  <main>
    ${e.photo ? `<div class="photo-lg tappable" data-photo="${esc(e.photo)}" data-act="openTitle" data-eid="${esc(e.id)}" aria-label="Galerie öffnen"></div>` : ''}
    <span class="pill">${esc(sp.name)}</span>
    ${infoBox}
    ${editing === 'info' ? '' : avaBoxHTML(e.id)}
    ${sp.kind === 'routes' ? `<section>
      <h2>${sp.id === 'bouldern' ? 'Boulder' : 'Routen'} (${(editing === 'routes' ? form.routes : e.routes || []).length})${(() => {
        // Skala, in der die Grade gerade angezeigt werden
        const k = editing === 'routes' ? form.scale : sc;
        const lbl = SCALES.FAMILIES[sp.scaleFamily]?.scales.find(s => s.key === k)?.label;
        return lbl ? ` · ${esc(lbl)}` : '';
      })()}</h2>
      ${routesBox}
    </section>` : ''}
    ${galSection(e.id)}
    <div class="actions">
      <button type="button" class="btn danger-outline" data-act="delEntry" data-id="${esc(e.id)}">Tour löschen</button>
    </div>
  </main>`;
}

const showTagsFor = sp => sp.kind === 'routes' || (sp.tags || []).length > 0;
const fieldLabel = f => f.unit ? `${f.label} (${f.unit})` : f.label;

// Felder der Info-Box (Datum, Disziplin, sportartspezifische Felder) – für „Neue Tour“ und Direkt-Bearbeiten
function infoFieldsHTML(sp) {
  return `<label class="field"><span>Datum</span>
      <input type="date" data-bind="formDate" value="${esc(form.date)}">
    </label>
    ${showTagsFor(sp) ? tagPickerHTML(sp) : ''}
    ${fieldsHTML(sp)}`;
}
// Mit Lawinenregion: unter der Region zuerst der automatische Bericht, danach klar getrennt die eigenen Angaben
function fieldsHTML(sp) {
  const all = sp.fields || [], html = list => list.map(f => fieldInputHTML(f, form.data, sp)).join('');
  const at = all.findIndex(f => f.type === 'avaregion');
  if (at < 0) return html(all);
  const rest = all.slice(at + 1).filter(f => !isAvaValue(f));
  return `${html(all.slice(0, at + 1).filter(f => !isAvaValue(f)))}${avaBoxHTML()}
    ${rest.length ? `<div class="own-head">Selbst eintragen</div>${html(rest)}` : ''}`;
}

// Routen-Editor: zuerst die Skala wählen, sie gilt für alle Routen dieser Tour
function routesEditorHTML(sp) {
  const fam = sp.scaleFamily ? SCALES.FAMILIES[sp.scaleFamily] : null;
  return `${fam && fam.scales.length > 1 ? `<div class="field"><span>Skala der Routen</span>
      <div class="seg-switch" role="group" aria-label="Skala der Routen">
        ${fam.scales.map(s => `<button type="button" class="${form.scale === s.key ? 'on' : ''}" data-act="setFormScale" data-sc="${esc(s.key)}">${esc(s.short)}</button>`).join('')}
      </div></div>` : ''}
    <div class="routes-head ${(sp.styles || []).length ? '' : 'no-style'}"><span>Grad</span><span>Name</span>${(sp.styles || []).length ? '<span>Art</span>' : ''}</div>
    <div id="routeslist">${form.routes.map((r, i) => routeRowEditHTML(r, i, sp)).join('') || '<p class="empty">Noch keine Route.</p>'}</div>
    <button type="button" class="btn add" data-act="addRoute">+ Route</button>`;
}

// Direkt bearbeitete Box in die Tour übernehmen
function cleanRoutes(routes, sp) {
  return (routes || []).filter(r => r.grade || (r.name || '').trim() || r.style).map(r => ({
    grade: r.grade || '',
    scale: r.scale || activeScale(sp),
    name: (r.name || '').trim(),
    style: r.style || '',
  }));
}
function commitInline(rerender = true) {
  const part = ui.inline?.part;
  const e = ui.inline && entryById(ui.inline.id);
  ui.inline = null; ui.mpOpen = null;
  if (e && form && form.key === 'inline' && form.id === e.id) {
    const sp = sportById(e.sportId);
    const before = JSON.stringify([e.date, e.tags, e.data, e.routes]);
    if (part === 'info') {
      e.date = form.date || e.date;
      e.tags = [...form.tags];
      e.data = structuredClone(form.data);
    } else if (part === 'routes') {
      e.routes = cleanRoutes(form.routes, sp);
      if (sp && form.scale) { sp.entryScale = form.scale; saveJSON(LS.sports, state.sports); }
    }
    if (JSON.stringify([e.date, e.tags, e.data, e.routes]) !== before) { saveEntries(); toast('Gespeichert'); }
  }
  form = null;
  if (rerender) { render(); reloadIfIdle(); }
}
function cancelInline() { ui.inline = null; ui.mpOpen = null; form = null; render(); }

const formState = f => JSON.stringify([f.date, f.tags, f.data, f.routes, f.scale]);
function initForm(existing, sportId) {
  const sp = sportById(existing ? existing.sportId : sportId) || state.sports[0];
  const fam = sp.scaleFamily ? SCALES.FAMILIES[sp.scaleFamily] : null;
  const valid = s => s && fam?.scales.some(x => x.key === s);
  const preferred = [sp.entryScale, activeScale(sp)].find(valid) || fam?.defaultScale || '';
  let f;
  if (existing) {
    const routes = structuredClone(existing.routes || []);
    f = {
      key: location.hash, isNew: false, id: existing.id, sportId: sp.id,
      date: existing.date || isoToday(),
      tags: [...(existing.tags || [])],
      data: structuredClone(existing.data || {}),
      routes,
      scale: [routes.find(r => r.scale)?.scale, preferred].find(valid) || preferred,
      photo: existing.photo || '',
    };
    // Alle Routen dieser Tour in der gewählten Skala bearbeiten
    for (const r of f.routes) {
      if (r.grade && r.scale && r.scale !== f.scale) r.grade = SCALES.convert(r.grade, r.scale, f.scale);
      r.scale = f.scale;
    }
  } else {
    f = {
      key: location.hash, isNew: true, id: uid(), sportId: sp.id,
      date: isoToday(), tags: [], data: {},
      routes: sp.kind === 'routes' ? [{ grade: '', scale: preferred, name: '', style: '' }] : [],
      scale: preferred,
      photo: '',
    };
  }
  f.snap = formState(f);
  return f;
}
const formDirty = () => !!form && (formState(form) !== form.snap || !!form.mediaAdded);

function gradeSelectHTML(route, idx, sp) {
  const sc = form?.scale || route.scale || activeScale(sp);
  const opts = SCALES.gradeOptions(sc);
  const curVal = route.grade || '';
  const hasCur = curVal && opts.includes(curVal);
  return `<select class="r-grade" data-bind="rGrade" data-i="${idx}" data-sc="${esc(sc)}" aria-label="Schwierigkeitsgrad">
    <option value="">Grad</option>
    ${!hasCur && curVal ? `<option value="${esc(curVal)}" selected>${esc(curVal)}</option>` : ''}
    ${opts.map(g => `<option value="${esc(g)}" ${g === curVal ? 'selected' : ''}>${esc(g)}</option>`).join('')}
  </select>`;
}

// Eine Begehungsart pro Route
function routeRowEditHTML(r, idx, sp) {
  const styles = sp.styles || [];
  const cur = r.style || '';
  // Sportarten ohne Begehungsarten (z. B. Bouldern): keine Spalte „Art“
  const row = `<div class="route-row ${styles.length ? '' : 'no-style'}" data-i="${idx}">
    ${gradeSelectHTML(r, idx, sp)}
    <input class="r-name" data-bind="rName" data-i="${idx}" value="${esc(r.name || '')}" placeholder="${sp.id === 'bouldern' ? 'Bouldername' : 'Routenname'}">
    ${styles.length ? `<select class="r-style" data-bind="rStyle" data-i="${idx}" aria-label="Begehungsart">
      <option value="">Art</option>
      ${cur && !styles.includes(cur) ? `<option value="${esc(cur)}" selected>${esc(cur)}</option>` : ''}
      ${styles.map(st => `<option value="${esc(st)}" ${st === cur ? 'selected' : ''}>${esc(st)}</option>`).join('')}
    </select>` : ''}
  </div>`;
  return swipeWrap(row, 'route', `data-i="${idx}"`);
}

// Gemeinsamer Block für Disziplin-/Tag-Auswahl
function tagPickerHTML(sp) {
  return `<div class="field tag-section"><span>${tagsLabel(sp)}</span>
    ${multiPickHTML('tags', sp.tags || [], form.tags, { act: 'toggleTag' })}
  </div>`;
}

// =====================================================================
// Lawinenbericht (EAWS-Daten, static.avalanche.report): Warnstufe und Lawinenprobleme je Warnregion und Tag.
// Gespeichert wird die Region als „Name (ID)“, damit sie in der Excel lesbar bleibt.
// =====================================================================
const AVA_PREFIXES = ['IT-32-BZ', 'IT-32-TN', 'AT-02', 'AT-03', 'AT-04', 'AT-05', 'AT-06', 'AT-07', 'AT-08', 'DE-BY', 'IT-21', 'IT-23', 'IT-25', 'IT-34', 'IT-36', 'IT-57', 'CH', 'FR'];
const AVA_PROBLEMS = { new_snow: 'Neuschnee', wind_slab: 'Triebschnee', persistent_weak_layers: 'Altschnee', wet_snow: 'Nassschnee', gliding_snow: 'Gleitschnee', cornices: 'Wechten', favourable_situation: 'Günstige Situation', no_distinct_avalanche_problem: 'Kein ausgeprägtes Problem' };
const AVA_RECENT = 'tb_ava_recent';
const avaId = v => (String(v || '').match(/\(([A-Z]{2}[\w-]*)\)\s*$/) || [])[1] || '';
const avaName = v => String(v || '').replace(/\s*\([A-Z]{2}[\w-]*\)\s*$/, '');
let avaRegionsP = null, avaRegions = null;
function loadAvaRegions() {
  if (avaRegions) return Promise.resolve(avaRegions);
  return avaRegionsP ||= new Promise((ok, fail) => {
    const s = document.createElement('script');
    s.src = 'lawinenregionen.js';
    s.onload = () => ok(avaRegions = typeof AVA_REGIONS !== 'undefined' ? AVA_REGIONS : []);
    s.onerror = () => { avaRegionsP = null; fail(new Error('Regionen nicht ladbar')); };
    document.head.appendChild(s);
  });
}
// Punkt-in-Polygon (Strahlverfahren), Koordinaten [Länge, Breite]
function inRing(lon, lat, ring) {
  let inside = false;
  for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
    const [xi, yi] = ring[i], [xj, yj] = ring[j];
    if ((yi > lat) !== (yj > lat) && lon < (xj - xi) * (lat - yi) / (yj - yi) + xi) inside = !inside;
  }
  return inside;
}
async function avaRegionAt(lat, lon) {
  const regions = await loadAvaRegions();
  return regions.find(r => r.p.some(ring => inRing(lon, lat, ring))) || null;
}
const avaValue = r => `${r.n} (${r.id})`;
function avaRemember(r) {
  const list = [r.id, ...loadJSON(AVA_RECENT, []).filter(x => x !== r.id)].slice(0, 6);
  saveJSON(AVA_RECENT, list);
}
const avaCache = {};
async function avaJSON(url) {
  if (!avaCache[url]) avaCache[url] = fetch(url, { signal: AbortSignal.timeout?.(30000) }).then(r => { if (!r.ok) throw new Error(r.status); return r.json(); }).catch(e => { delete avaCache[url]; throw e; });
  return avaCache[url];
}
// Vollständiger Lawinenlagebericht einer Region an einem Tag, gekürzt auf das, was die App anzeigt.
// Deutsche Fassung, wenn vorhanden. Die letzten Berichte bleiben auf dem Gerät (offline am Berg lesbar).
const AVA_REPORTS = 'tb_ava_reports';
const AVA_LEVELS = { low: 1, moderate: 2, considerable: 3, high: 4, very_high: 5 };
const AVA_LEVEL_NAMES = ['', 'Gering', 'Mäßig', 'Erheblich', 'Groß', 'Sehr groß'];
const AVA_SIZES = ['', 'klein', 'mittel', 'groß', 'sehr groß', 'extrem groß'];
const AVA_TIMES = { earlier: 'zuerst', later: 'im Tagesverlauf' };
const AVA_TENDENCY = { steady: 'gleichbleibend', increasing: 'zunehmend', decreasing: 'abnehmend' };
const AVA_PATTERNS = { DP1: 'Bodennahe Schwachschicht', DP2: 'Gleitschnee', DP3: 'Regen', DP4: 'Kalt auf warm / warm auf kalt', DP5: 'Schnee nach langer Kälteperiode', DP6: 'Lockerer Schnee und Wind', DP7: 'Schneearm neben schneereich', DP8: 'Eingeschneiter Oberflächenreif', DP9: 'Eingeschneiter Graupel', DP10: 'Frühjahrssituation' };
const AVA_ICONS = ['new_snow', 'wind_slab', 'persistent_weak_layers', 'wet_snow', 'gliding_snow', 'cornices', 'no_distinct_avalanche_problem'];
// Berichtstexte enthalten HTML: in reinen Text mit Zeilenumbrüchen und Aufzählungen umwandeln
function avaText(html) {
  const t = String(html || '').replace(/<li[^>]*>/gi, '\n• ').replace(/<br\s*\/?>|<\/(p|h\d|ul|ol|div)>/gi, '\n').replace(/^\s*\*\s+/gm, '• ');
  return new DOMParser().parseFromString(t, 'text/html').body.textContent.replace(/[ \t ]+/g, ' ').replace(/ ?\n ?/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}
function avaCompact(b, level) {
  if (!b) return { level, ratings: [], problems: [], texts: [] };
  const el = e => ({ lo: e?.lowerBound || '', hi: e?.upperBound || '' });
  const texts = [
    ['Lawinengefahr', b.avalancheActivity?.comment],
    ['Schneedecke', b.snowpackStructure?.comment],
    ['Wetter', b.weatherForecast?.comment],
    ['Wetterrückblick', b.weatherReview?.comment],
    ['Tendenz', [].concat(b.tendency || []).map(t => [AVA_TENDENCY[t.tendencyType] ? `Lawinengefahr ${AVA_TENDENCY[t.tendencyType]}.` : '', avaText(t.highlights), avaText(t.comment)].filter(Boolean).join('\n')).join('\n')],
  ].map(([h, t]) => [h, avaText(t)]).filter(x => x[1]);
  return {
    level,
    ratings: (b.dangerRatings || []).map(r => ({ v: AVA_LEVELS[r.mainValue] || 0, t: r.validTimePeriod || '', ...el(r.elevation) })).filter(r => r.v),
    problems: (b.avalancheProblems || []).map(p => ({ type: p.problemType, asp: p.aspects || [], size: p.avalancheSize || 0, t: p.validTimePeriod || '', text: avaText(p.comment), ...el(p.elevation) })),
    head: avaText(b.avalancheActivity?.highlights),
    texts,
    patterns: (b.customData?.LWD_Tyrol?.dangerPatterns || []).map(x => AVA_PATTERNS[x]).filter(Boolean),
    source: b.source?.provider?.name || '',
    url: /^https:\/\//.test(b.source?.provider?.website || '') ? b.source.provider.website : '',
    published: b.publicationTime || '',
  };
}
const avaReps = {};   // „Datum|Region“ -> { s: 'loading' | 'ok' | 'none' | 'offline', r: Bericht }
const avaPending = {};
function avaStore(key, r) {
  const list = loadJSON(AVA_REPORTS, []).filter(x => x.key !== key);
  // Nur Zwischenspeicher: ist kein Platz, wird er stillschweigend nicht geschrieben
  try { localStorage.setItem(AVA_REPORTS, JSON.stringify([{ key, at: Date.now(), r }, ...list].slice(0, 30))); } catch { }
}
function avaReport(date, id) {
  const key = `${date}|${id}`;
  if (avaPending[key]) return avaPending[key];
  const saved = loadJSON(AVA_REPORTS, []).find(x => x.key === key);
  // Berichte vergangener Tage ändern sich nicht mehr; der aktuelle wird nach einer Stunde neu geholt
  if (saved && (isoToday() > date && saved.at > toTs(date) + 2 * 864e5 || Date.now() - saved.at < 36e5)) {
    avaReps[key] = { s: 'ok', r: saved.r };
    return Promise.resolve(saved.r);
  }
  avaReps[key] = saved ? { s: 'ok', r: saved.r } : { s: 'loading' };
  const base = `https://static.avalanche.report/eaws_bulletins/${date}/${date}`;
  return avaPending[key] = (async () => {
    try {
      const level = (await avaJSON(`${base}.ratings.json`)).maxDangerRatings?.[id];
      if (!level) throw new Error('404');
      const pre = AVA_PREFIXES.find(p => id.startsWith(p + '-') || id === p);
      const find = j => (j?.bulletins || []).find(x => (x.regions || []).some(r => r.regionID === id));
      let b = null, complete = true;
      if (pre) {
        b = find(await avaJSON(`${base}-${pre}.de.json`).catch(() => null));
        if (!b) b = find(await avaJSON(`${base}-${pre}.json`).catch(e => { if (!/^404$/.test(e.message)) complete = false; return null; }));
      }
      const r = avaCompact(b, level);
      if (complete) avaStore(key, r);
      avaReps[key] = { s: 'ok', r };
      return r;
    } catch (e) {
      if (saved) return saved.r;
      avaReps[key] = { s: /^404$/.test(e.message) ? 'none' : 'offline' };
      return null;
    } finally { delete avaPending[key]; }
  })();
}
const avaProblemText = r => [...new Set(r.problems.map(p => AVA_PROBLEMS[p.type] || p.type))].join(', ');
const avaMatches = r => !!form && String(form.data.lws ?? '') === String(r.level) && (form.data.lawinenprobleme || '') === avaProblemText(r);

// Warnstufe und Probleme für Region + Datum ins Formular schreiben
async function avaLoad(quiet = false) {
  if (!form) return;
  const f = form, sp = sportById(f.sportId);
  const rf = (sp?.fields || []).find(x => x.type === 'avaregion');
  const id = avaId(f.data[rf?.key]);
  if (!id || !f.date) return;
  const d = f.date, has = k => sp.fields.some(x => x.key === k);
  const p = avaReport(d, id);
  avaRefresh();
  const r = await p;
  if (form !== f || f.date !== d || avaId(f.data[rf.key]) !== id) return;
  const prev = f.avaWritten;
  if (r) {
    const probs = avaProblemText(r);
    if (has('lws')) f.data.lws = String(r.level);
    if (has('lawinenprobleme') && (probs || prev && f.data.lawinenprobleme === prev.probs)) f.data.lawinenprobleme = probs;
    f.avaWritten = { lws: String(r.level), probs };
    f.avaManual = false;
  } else if (prev) {
    // Werte des vorigen Berichts gelten für diesen Tag nicht
    if (f.data.lws === prev.lws) f.data.lws = '';
    if (f.data.lawinenprobleme === prev.probs) f.data.lawinenprobleme = '';
    f.avaWritten = null;
  }
  avaRefresh();
  if (!quiet) toast(r ? `Lawinenbericht geladen: Stufe ${r.level}` : avaReps[`${d}|${id}`]?.s === 'offline' ? 'Lawinenbericht nicht erreichbar.' : 'Für diesen Tag gibt es keinen Lawinenbericht.');
}

// --- Anzeige des Berichts (Formular und Tour-Ansicht) ---
const avaElev = x => {
  const n = v => v === 'treeline' ? 'der Waldgrenze' : `${v} m`;
  if (x.lo && x.hi) return `zwischen ${n(x.lo)} und ${n(x.hi)}`;
  return x.lo ? `über ${n(x.lo)}` : x.hi ? `unter ${n(x.hi)}` : '';
};
const avaLevelIcon = v => `<img class="ava-lvl" src="symbole/stufe-${v >= 4 ? '4-5' : v}.svg" alt="">`;
function avaMiniRose(asp) {
  const on = asp.map(a => a.replace(/E/g, 'O'));
  const pt = deg => { const a = deg * Math.PI / 180; return `${(20 + 18 * Math.sin(a)).toFixed(1)} ${(20 - 18 * Math.cos(a)).toFixed(1)}`; };
  return `<svg class="ava-rose" viewBox="0 0 40 40" role="img" aria-label="${esc(ASPECTS.filter(a => on.includes(a)).join(', '))}">${ASPECTS.map((a, i) =>
    `<path class="${on.includes(a) ? 'on' : ''}" d="M20 20 L${pt(i * 45 - 22.5)} A18 18 0 0 1 ${pt(i * 45 + 22.5)} Z"/>`).join('')}</svg>`;
}
function avaReportHTML(r, key) {
  const open = ui.avaFull === key;
  const ratings = r.ratings.length ? [...r.ratings].sort((a, b) => (a.t === 'later') - (b.t === 'later') || b.v - a.v) : [{ v: r.level }];
  const probIcon = p => AVA_ICONS.includes(p.type) ? `<img class="ava-prob-img" src="symbole/${p.type}.svg" alt="">` : '';
  const name = p => AVA_PROBLEMS[p.type] || p.type;
  const pub = r.published ? new Date(r.published) : null;
  return `<div class="ava-levels">${ratings.map(x => `<div class="ava-level">${avaLevelIcon(x.v)}
      <span><b>${x.v} – ${AVA_LEVEL_NAMES[x.v]}</b>${[avaElev(x), AVA_TIMES[x.t]].filter(Boolean).map(t => `<small>${esc(t)}</small>`).join('')}</span></div>`).join('')}</div>
    ${r.problems.length ? `<div class="ava-probs ${open ? 'full' : ''}">${r.problems.map((p, i) => open
      ? `<div class="ava-prob">${probIcon(p)}<span><b>${esc(name(p))}</b>${[avaElev(p), AVA_TIMES[p.t], AVA_SIZES[p.size] ? `Lawinengröße: ${AVA_SIZES[p.size]}` : ''].filter(Boolean).map(t => `<small>${esc(t)}</small>`).join('')}</span>${p.asp.length ? avaMiniRose(p.asp) : ''}
          ${p.text && p.text !== r.problems[i + 1]?.text ? `<p>${esc(p.text)}</p>` : ''}</div>`
      : `<div class="ava-prob">${probIcon(p)}<small>${esc(name(p))}</small></div>`).join('')}</div>` : ''}
    ${open ? `<div class="ava-texts">
      ${r.head ? `<p><b>${esc(r.head)}</b></p>` : ''}
      ${r.patterns?.length ? `<h4>Gefahrenmuster</h4><p>${esc(r.patterns.join(', '))}</p>` : ''}
      ${r.texts.map(([h, t]) => `<h4>${esc(h)}</h4><p>${esc(t)}</p>`).join('')}
      ${r.source ? `<p class="muted ava-src">${r.url ? `<a href="${esc(r.url)}" target="_blank" rel="noopener">${esc(r.source)}</a>` : esc(r.source)}${pub && !isNaN(pub) ? ` · ${fmtDate(pub.getTime())}, ${hhmm(pub)} Uhr` : ''}</p>` : ''}
    </div>` : ''}
    ${r.texts.length || r.problems.length ? `<button type="button" class="btn subtle ava-toggle" data-act="avaToggle" data-key="${esc(key)}" aria-expanded="${open}">${open ? 'Bericht einklappen' : 'Vollständigen Bericht anzeigen'}</button>` : ''}`;
}
// Block „Lawinenbericht“. Ohne Tour-ID gehört er zum offenen Formular und enthält dort auch LWS und Lawinenprobleme.
function avaBoxHTML(eid = '') {
  const src = eid ? entryById(eid) : form, sp = src && sportById(src.sportId);
  if (!sp) return '';
  const rf = sp.fields.find(f => f.type === 'avaregion');
  const id = avaId(src.data?.[rf?.key]), key = `${src.date}|${id}`;
  if (eid && !id) return '';
  if (id && src.date && !avaReps[key]) avaReport(src.date, id).then(avaRefresh);
  const st = id ? avaReps[key] : null;
  let manual = '';
  if (!eid) {
    const auto = st?.s === 'ok' && avaMatches(st.r);
    if (auto && !form.avaWritten) form.avaWritten = { lws: String(st.r.level), probs: avaProblemText(st.r) };
    manual = st?.s === 'loading' ? ''
      : auto && !form.avaManual ? '<button type="button" class="btn subtle ava-toggle" data-act="avaManual">Werte selbst ändern</button>'
      : `<div class="ava-manual">${sp.fields.filter(isAvaValue).map(f => fieldInputHTML(f, form.data, sp)).join('')}</div>`;
  }
  const body = !st ? '' : st.s === 'ok' ? avaReportHTML(st.r, key)
    : `<p class="muted ava-note">${{ loading: 'Bericht wird geladen …', none: 'Für diesen Tag gibt es keinen Lawinenbericht.', offline: 'Lawinenbericht nicht erreichbar.' }[st.s]}</p>`;
  return `<div class="ava-box ${st?.s === 'ok' ? 'is-auto' : ''}" data-eid="${esc(eid)}">
    ${st ? `<div class="ava-head"><b>Lawinenbericht ${esc(fmtDateISO(src.date))}</b>${st.s === 'ok' ? '<span class="tag accent">Automatisch</span>' : ''}</div>` : ''}
    ${body}${manual}</div>`;
}
const isAvaValue = f => f.key === 'lws' || f.key === 'lawinenprobleme';
// Nur den Berichtsblock neu aufbauen, damit ein gerade benutztes Eingabefeld die Tastatur behält
function avaRefresh() {
  $$('.ava-box').forEach(el => { if (el.dataset.eid || form) el.outerHTML = avaBoxHTML(el.dataset.eid); });
}
async function avaSetRegion(r) {
  if (!form || !r) return;
  const sp = sportById(form.sportId);
  const rf = (sp?.fields || []).find(f => f.type === 'avaregion');
  if (!rf) return;
  form.data[rf.key] = avaValue(r);
  avaRemember(r);
  ui.avaPick = false;
  render();
  await avaLoad();
}
// Standort bestimmen; klappt es nicht, öffnet sich die Regionsliste
function avaLocate(openListOnFail = true) {
  const fail = () => { if (openListOnFail && form) { ui.avaPick = true; render(); } };
  if (!navigator.geolocation) return fail();
  navigator.geolocation.getCurrentPosition(async pos => {
    try {
      const r = await avaRegionAt(pos.coords.latitude, pos.coords.longitude);
      if (r) avaSetRegion(r); else { toast('Standort liegt in keiner Lawinen-Warnregion.'); fail(); }
    } catch { fail(); }
  }, fail, { timeout: 10000, maximumAge: 600000 });
}

function viewAvaPicker() {
  const regions = avaRegions;
  if (!regions) { loadAvaRegions().then(r => ui.avaPick && r && render()).catch(() => { ui.avaPick = false; toast('Regionen konnten nicht geladen werden.'); }); return ''; }
  return `<div class="backdrop" data-act="avaClose"></div>
  <div class="sheet" role="dialog" aria-label="Lawinenregion wählen">
    <div class="sheet-head"><h3>Lawinenregion</h3><button class="icon-btn" data-act="avaClose" aria-label="Schließen">✕</button></div>
    <input class="ava-search" type="search" placeholder="Region suchen" data-bind="avaSearch" value="${esc(ui.avaSearch || '')}">
    <div class="ava-list" id="avalist">${avaListHTML()}</div>
  </div>`;
}
function avaListHTML() {
  const regions = avaRegions || [];
  const q = (ui.avaSearch || '').trim().toLowerCase();
  const recent = loadJSON(AVA_RECENT, []).map(id => regions.find(r => r.id === id)).filter(Boolean);
  const list = q ? regions.filter(r => r.n.toLowerCase().includes(q) || r.id.toLowerCase().includes(q)).slice(0, 60) : recent;
  const country = id => ({ AT: 'Österreich', DE: 'Bayern', CH: 'Schweiz', FR: 'Frankreich', IT: 'Italien' }[id.slice(0, 2)] || '');
  if (!list.length) return `<p class="muted ava-empty">${q ? 'Keine Region gefunden.' : 'Namen der Region oder des Gebirges eingeben.'}</p>`;
  return (q ? '' : '<div class="filter-label">Zuletzt gewählt</div>') + list.map(r => `<button type="button" class="ava-item" data-act="avaChoose" data-id="${esc(r.id)}">
    <span>${esc(r.n)}</span><span class="muted">${esc(country(r.id))}</span></button>`).join('');
}
// Neue Tour: Region automatisch bestimmen – per Standort, wenn freigegeben, sonst die zuletzt gewählte
async function avaAuto() {
  if (!form || form.avaAutoDone) return;
  form.avaAutoDone = true;
  const sp = sportById(form.sportId);
  const rf = (sp?.fields || []).find(f => f.type === 'avaregion');
  if (!rf || form.data[rf.key]) return;
  let granted = false;
  try { granted = (await navigator.permissions?.query({ name: 'geolocation' }))?.state === 'granted'; } catch { }
  if (granted) return avaLocate(false);
  const last = loadJSON(AVA_RECENT, [])[0];
  if (!last) return;
  try {
    const r = (await loadAvaRegions()).find(x => x.id === last);
    if (r && form && !form.data[rf.key]) { form.data[rf.key] = avaValue(r); render(); avaLoad(true); }
  } catch { }
}

// Ausrichtung: Expositionsrose wie im Lawinenlagebericht, mehrere Sektoren wählbar (gespeichert als „N, NO“)
const ASPECTS = ['N', 'NO', 'O', 'SO', 'S', 'SW', 'W', 'NW'];
const isAspectField = f => f.type === 'chips' && f.key === 'ausrichtung';
const parseAspects = v => { const on = String(v ?? '').toUpperCase().split(/[^A-Z]+/); return ASPECTS.filter(a => on.includes(a)); };
function aspectRoseHTML(f, val) {
  const on = parseAspects(val), C = 110, R = 84;
  const pt = (deg, r) => { const a = deg * Math.PI / 180; return `${(C + r * Math.sin(a)).toFixed(1)} ${(C - r * Math.cos(a)).toFixed(1)}`; };
  return `<svg class="rose" viewBox="0 0 220 220" role="group" aria-label="${esc(fieldLabel(f))}">
    ${ASPECTS.map((a, i) => {
      const [x, y] = pt(i * 45, 98).split(' '), sel = on.includes(a);
      return `<g class="rose-sec ${sel ? 'on' : ''}" role="button" aria-pressed="${sel}" aria-label="${a}" data-act="toggleAspect" data-k="${esc(f.key)}" data-v="${a}">
        <path d="M${C} ${C} L${pt(i * 45 - 22.5, R)} A${R} ${R} 0 0 1 ${pt(i * 45 + 22.5, R)} Z"/>
        <text x="${x}" y="${y}">${a}</text></g>`;
    }).join('')}
  </svg>`;
}

function fieldInputHTML(f, d, sp) {
  const val = d[f.key];
  const ph = f.placeholder ? ` placeholder="${esc(f.placeholder)}"` : '';
  const label = `<span>${esc(fieldLabel(f))}</span>`;
  if (f.type === 'textarea') {
    return `<label class="field">${label}
      <textarea rows="3" data-bind="fVal" data-k="${esc(f.key)}"${ph}>${esc(val ?? '')}</textarea></label>`;
  }
  if (f.type === 'number') {
    return `<label class="field">${label}
      <input inputmode="decimal" autocomplete="off" data-bind="fNum" data-k="${esc(f.key)}" value="${esc(val != null ? fmtNum(val) : '')}"${ph}></label>`;
  }
  if (isAspectField(f)) return `<div class="field">${label}${aspectRoseHTML(f, val)}</div>`;
  if (f.type === 'chips') {
    const opts = Array.isArray(f.options) ? f.options : String(f.options ?? '').split(',').map(x => x.trim()).filter(Boolean);
    return `<div class="field">${label}
      <div class="ranges" style="margin-bottom:0;">
        ${opts.map(o => `<button type="button" class="chip ${String(val ?? '') === o ? 'on' : ''}" data-act="setChipField" data-k="${esc(f.key)}" data-v="${esc(o)}">${esc(o)}</button>`).join('')}
      </div></div>`;
  }
  if (f.type === 'avaregion') {
    // Lawinenregion: per Standort oder aus der Liste; lädt Warnstufe und Lawinenprobleme des Tourtags
    return `<div class="field">${label}
      <div class="ava-row">
        <button type="button" class="ava-pick ${val ? '' : 'is-empty'}" data-act="avaOpen" data-k="${esc(f.key)}">${esc(avaName(val) || 'Region wählen')}</button>
        <button type="button" class="btn small" data-act="avaLocate">Standort</button>
      </div></div>`;
  }
  if (f.type === 'grade') {
    const sc = d[`${f.key}_scale`] || activeScale(sp);
    const opts = SCALES.gradeOptions(sc);
    return `<label class="field">${label}
      <select data-bind="fGrade" data-k="${esc(f.key)}" data-sc="${esc(sc)}">
        <option value="">–</option>
        ${opts.map(g => `<option value="${esc(g)}" ${g === val ? 'selected' : ''}>${esc(g)}</option>`).join('')}
      </select></label>`;
  }
  return `<label class="field">${label}
    <input type="text" data-bind="fVal" data-k="${esc(f.key)}" value="${esc(val ?? '')}"${ph}></label>`;
}

function viewEntryForm(entryId, sportIdParam) {
  const existing = entryId ? entryById(entryId) : null;
  if (entryId && !existing) return notFound();
  if (!form || form.key !== location.hash) form = initForm(existing, sportIdParam);
  const sp = sportById(form.sportId);
  if (!sp) return notFound();
  if (!existing && !form.avaAutoDone && (sp.fields || []).some(f => f.type === 'avaregion')) setTimeout(avaAuto, 0);
  const backHref = existing ? `#/entry/${esc(existing.id)}` : `#/sport/${esc(sp.id)}`;

  return `${header(existing ? `${sp.name} bearbeiten` : sp.name, { back: backHref, guard: true })}
  <main>
    <p class="pill">${existing ? 'Bearbeiten' : 'Neue Tour'}</p>
    <div class="card-flat">${infoFieldsHTML(sp)}</div>
    ${sp.kind === 'routes' ? `<section>
      <h2>${sp.id === 'bouldern' ? 'Boulder' : 'Routen'}</h2>
      <div class="card-flat">${routesEditorHTML(sp)}</div>
    </section>` : ''}
    ${galSection(form.id)}
    <div class="actions">
      <button type="button" class="btn primary" data-act="saveEntry">Speichern</button>
      ${existing ? `<button type="button" class="btn danger-outline" data-act="delEntry" data-id="${esc(existing.id)}">Löschen</button>` : ''}
    </div>
  </main>`;
}

// =====================================================================
// Neue Sportart mit frei zusammenklickbaren Feldern
// =====================================================================
function initSportBuilder() {
  return {
    key: location.hash,
    name: '',
    withDifficulty: false,
    scaleFamily: 'rope',
    fields: [
      { key: 'berg', label: 'Berg / Route', type: 'text', unit: '', options: '' },
      { key: 'land', label: 'Land', type: 'text', unit: '', options: '' },
      { key: 'hm', label: 'Höhenmeter', type: 'number', unit: 'hm', options: '' },
      { key: 'bemerkung', label: 'Bemerkung', type: 'textarea', unit: '', options: '' },
    ],
  };
}

function viewNewSport() {
  if (!sportBuilder || sportBuilder.key !== location.hash) { sportBuilder = initSportBuilder(); sportBuilder.snap = JSON.stringify([sportBuilder.name, sportBuilder.fields, sportBuilder.withDifficulty]); }
  const b = sportBuilder;
  return `${header('Neue Sportart', { back: '#/', guard: true })}
  <main>
    <div class="card-flat">
      <label class="field"><span>Name der Sportart</span>
        <input type="text" data-bind="sbName" value="${esc(b.name)}">
      </label>
      <label class="check-inline">
        <input type="checkbox" data-bind="sbDiff" ${b.withDifficulty ? 'checked' : ''}>
        <span>Schwierigkeitsgrad &amp; Diagramm aktivieren</span>
      </label>
      ${b.withDifficulty ? `<label class="field"><span>Schwierigkeitsskala</span>
        <select data-bind="sbFamily">
          <option value="rope" ${b.scaleFamily === 'rope' ? 'selected' : ''}>Seilklettern (UIAA / Franz. / YDS / Norw.)</option>
          <option value="boulder" ${b.scaleFamily === 'boulder' ? 'selected' : ''}>Bouldern (Fontainebleau / V-Skala)</option>
          <option value="ice" ${b.scaleFamily === 'ice' ? 'selected' : ''}>Eisklettern (WI-Skala)</option>
        </select>
      </label>` : ''}
    </div>

    <section>
      <h2>Eigene Felder</h2>
      <div id="builderfields">
        ${b.fields.map((f, i) => `<div class="builder-card" data-i="${i}">
          <div class="builder-top">
            <input type="text" placeholder="Feldname" data-bind="sbFLabel" data-i="${i}" value="${esc(f.label)}">
            <select data-bind="sbFType" data-i="${i}">
              <option value="text" ${f.type === 'text' ? 'selected' : ''}>Text</option>
              <option value="number" ${f.type === 'number' ? 'selected' : ''}>Zahl</option>
              <option value="chips" ${f.type === 'chips' ? 'selected' : ''}>Auswahl-Chips</option>
              <option value="textarea" ${f.type === 'textarea' ? 'selected' : ''}>Mehrzeilig</option>
              ${f.type === 'avaregion' ? '<option value="avaregion" selected>Lawinenregion</option>' : ''}
            </select>
          </div>
          <div class="builder-extra">
            ${f.type === 'number' ? `<input type="text" placeholder="Einheit" data-bind="sbFUnit" data-i="${i}" value="${esc(f.unit || '')}">` : ''}
            ${f.type === 'chips' ? `<input type="text" placeholder="Werte, mit Komma getrennt" data-bind="sbFOpts" data-i="${i}" value="${esc(f.options || '')}">` : ''}
            <button type="button" class="btn small danger-outline" data-act="sbRemField" data-i="${i}" style="margin-left:auto;">Entfernen</button>
          </div>
        </div>`).join('')}
      </div>
      <button type="button" class="btn add" data-act="sbAddField">+ Feld</button>
    </section>

    <div class="actions">
      <button type="button" class="btn primary" data-act="sbSave">Sportart anlegen</button>
    </div>
  </main>`;
}

// =====================================================================
// Sync & Helpcenter
// =====================================================================
function viewSync() {
  const dirty = !!localStorage.getItem(LS.dirty);
  return `<div class="backdrop" data-act="closeSync"></div>
  <div class="sheet" role="dialog" aria-label="Daten">
    <div class="sheet-head"><h3>Daten</h3><button class="icon-btn" data-act="closeSync" aria-label="Schließen">✕</button></div>
    <p class="muted sheet-note">${lastExportText()}${dirty ? '<br><b class="warn">Nicht gesichert</b>' : ''}</p>
    <button class="btn primary" data-act="syncExport">Sichern</button>
    <label class="btn">Laden<input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" data-bind="importFile" hidden></label>
  </div>`;
}

const HELP_TOP = 'Oben rechts: <b>!</b> öffnet dieses Helpcenter, die <b>Sprechblase</b> das Feedback, der runde Knopf zeigt, ob alles gesichert ist (grüner ✓ / rotes ✕). Antippen öffnet Sichern und Laden. Ganz unten steht die Version.';
// Begriffe: Begehungsarten und Disziplinen, jeweils nur die, die diese Sportart verwendet
const TERMS = {
  Onsight: 'Im ersten Versuch im Vorstieg ohne Sturz und ohne Pause, ohne vorher Infos zur Route zu haben.',
  Flash: 'Im ersten Versuch ohne Sturz und ohne Pause, aber mit Vorinformationen (z. B. zugeschaut oder erklärt bekommen).',
  Rotpunkt: 'Im Vorstieg ohne Sturz und ohne Pause im Seil, nach vorherigen Versuchen.',
  Vorstieg: 'Im Vorstieg geklettert, aber mit Sturz oder Pause im Seil. Zählt deshalb nicht für „schwerste Route“.',
  Toprope: 'Seil oben bereits umgelenkt. Zählt nicht für „schwerste Route“.',
  Nachstieg: 'Als Zweiter am Seil, das der Vorsteiger von oben sichert.',
  Projekt: 'Noch nicht sauber durchgestiegen.',
  Sportklettern: 'Mit Bohrhaken abgesicherte Routen, meist eine Seillänge.',
  Alpin: 'Mehrere Seillängen im Gebirge, mit Zu- und Abstieg.',
  Trad: 'Sicherungen (Klemmkeile, Friends) legst du selbst.',
  Indoor: 'In der Kletter- oder Boulderhalle.',
  Outdoor: 'Draußen am Fels.',
  Fels: 'Am natürlichen Fels.',
  Board: 'Trainingswand mit festem Griffbild (z. B. Kilter- oder Moonboard).',
};
function termsHTML(sp) {
  if (!sp) return '';
  const part = (title, keys) => {
    const known = keys.filter(k => TERMS[k]);
    return known.length ? `<p><b>${title}</b></p><ul>${known.map(k => `<li><b>${esc(k)}</b>: ${TERMS[k]}</li>`).join('')}</ul>` : '';
  };
  return part('Begehungsarten', sp.styles || []) + part(sp.kind === 'routes' ? 'Disziplinen' : 'Tags', sp.tags || []);
}

function helpContent() {
  const { parts: p, q } = route();
  const li = a => `<ul>${a.map(x => `<li>${x}</li>`).join('')}</ul>`;
  if (p[0] === 'sport' && p[1]) {
    const sp = sportById(p[1]);
    return [`Du befindest dich auf der Sportart-Seite <b>${esc(sp?.name || '')}</b>.`, li([
      'Doppeltipp auf den Namen oben benennt die Sportart um.',
      '„+ Tour“ erfasst direkt eine neue Tour für diese Sportart.',
      ...(sportHasChart(sp) ? [
        'Die Schwierigkeitsskala stellst du direkt auf der Karte um – alle Touren im Diagramm, in den Kacheln und in der Liste werden umgerechnet angezeigt, egal in welcher Skala sie eingetragen wurden.',
        '„Umrechnung“ rechts neben „Schwierigkeitsskala“ öffnet eine Tabelle, in der du siehst, welcher Grad welchem in den anderen Skalen entspricht. Die gerade gewählte Skala ist farbig.',
        'Über die Chips filterst du nach einer Disziplin und einer Begehungsart; nochmal antippen zeigt wieder alle. Mit dem Schieberegler „Zeitraum“ wählst du zwischen dem letzten Monat (rechts) und allen Touren (ganz links).',
        ...(sp?.kind === 'routes' ? ['Der Umschalter über dem Diagramm wechselt zwischen „Schwerste Route“ (schwerste Route je Tag) und „Routen gesamt“ (Anzahl gekletterter Routen über die Zeit).'] : []),
        'Antippen im Diagramm zeigt die Details dieses Tages; ein weiterer Tipp öffnet die Tour.',
      ...(sp?.styles?.includes('Rotpunkt') ? [
        '<b>Schwerste Route</b> zählt alle Routen außer Toprope und Vorstieg und außer Indoor-Touren.',
        '<b>Schwerste je Disziplin</b> zählt alle Routen außer Toprope und Vorstieg – auch für die Kachel „Indoor“.',
        '<b>Schwerste je Begehungsart</b> zeigt für jede Begehungsart (auch Toprope und Vorstieg) die schwerste Route, draußen und in der Halle.',
        'Im Diagramm sind Toprope- und Vorstieg-Routen bei „Alle“ ausgeblendet; sie erscheinen, wenn du bei Begehungsart „Toprope“ bzw. „Vorstieg“ wählst.',
      ] : []),
      ] : []),
      'Links neben der Tourenliste ist eine Zeitleiste: den Griff anfassen und ziehen springt schnell durch die Touren, Monat und Datum erscheinen groß in der Mitte. Antippen der Leiste springt direkt an die Stelle.',
      'Nach links wischen über eine Tour → „Löschen“.',
    ]) + termsHTML(sp)];
  }
  if (p[0] === 'entry') {
    const esp = sportById(p[1] === 'new' ? q.get('sport') : entryById(p[1])?.sportId);
    return ['Du befindest dich auf der <b>Tour-Seite</b>.', li([
      'Alle Felder sind freiwillig – nichts muss ausgefüllt werden.',
      'Beim Klettern und Bouldern wählst du die Disziplin im Auswahlfeld – mehrere gleichzeitig sind möglich. Bei den Routen wählst du zuerst die Skala; sie gilt für alle Routen dieser Tour. Darunter tickst du beliebig viele Routen schnell untereinander.',
      'Unter „Art“ wählst du pro Route eine Begehungsart. Bei „+ Route“ wird die Begehungsart der Route davor übernommen, der Grad bleibt leer.',
      ...((esp?.fields || []).some(isAspectField) ? ['Die „Ausrichtung“ wählst du in der Rose wie im Lawinenlagebericht: Himmelsrichtung antippen färbt sie blau, nochmal antippen nimmt sie wieder weg. Mehrere Richtungen sind möglich.'] : []),
      ...((esp?.fields || []).some(f => f.type === 'avaregion') ? ['Lawinenbericht bei Skitouren: Unter „Lawinenregion“ tippst du auf „Standort“ oder wählst die Warnregion aus der Liste (Suche nach Region oder Gebirge). Die App lädt dann für das Tourdatum die Warnstufe in „LWS“ und die Lawinenprobleme. Der graue Block darunter kommt automatisch aus dem Bericht: Warnstufe je Höhenlage und die Lawinenprobleme mit ihren Symbolen. „Vollständigen Bericht anzeigen“ klappt Expositionen, Gefahrenbeschreibung, Schneedecke, Wetter und Tendenz aus, soweit der Warndienst sie veröffentlicht. „Werte selbst ändern“ öffnet LWS und Lawinenprobleme zum Überschreiben. Alles unter „Selbst eintragen“ füllst du selbst aus. In der gespeicherten Tour steht der Bericht unter den Angaben; die letzten 30 Berichte bleiben offline lesbar. Ändert sich das Datum, wird der Bericht neu geladen. Bei einer neuen Tour wird die Region automatisch gesetzt: per Standort, wenn du ihn freigegeben hast, sonst die zuletzt gewählte. Quelle: die offiziellen Lawinenwarndienste (EAWS), für Österreich, Bayern, Schweiz, Frankreich und Italien.'] : []),
      'In einer gespeicherten Tour bearbeitest du eine ganze Box per Doppeltipp darauf. „✓ Fertig“ oder Tippen daneben speichert.',
      'Zurück geht es mit ‹ oben links. Bei ungespeicherten Werten kommt vorher ein kurzer Hinweis.',
      'Unter „Fotos & Videos“ kannst du Bilder oder Videos hinzufügen. Ein Foto antippen und „★ Als Hauptbild“ wählen setzt das Bild für die Listen.',
    ]) + termsHTML(esp)];
  }
  if (p[0] === 'new-sport') {
    return ['Du befindest dich auf der Seite <b>Neue Sportart</b>.', li([
      'Vergib einen Namen und klicke dir die gewünschten Felder frei zusammen.',
      'Aktivierst du „Schwierigkeitsgrad & Diagramm“, erscheint auf der Sportart-Seite ein Schwierigkeits-Verlauf.',
    ])];
  }
  if (p[0] === 'fb') {
    return ['Du befindest dich im <b>Feedback-Bereich</b>.', li([
      'Hier sammelst du Ideen und Hinweise zur App; beim Sichern landen sie im Blatt „Feedback“ der Excel-Datei.',
      'Statt zu tippen kannst du mit dem Mikrofon-Symbol der iPhone-Tastatur diktieren – der Text landet direkt im Feld.',
    ])];
  }
  return ['Du befindest dich auf der <b>Startseite</b>.', li([
    '<b>Tour hinzufügen</b> oben legt sofort eine neue Tour für eine beliebige Sportart an.',
    '<b>Letzte Touren</b> zeigt die neuesten Touren und lässt sich aufklappen. Aufgeklappt gibt es links eine Zeitleiste zum schnellen Springen.',
    'Lange Listen ohne Datum (z. B. Sportarten) sind alphabetisch; ihre Leiste springt nach Anfangsbuchstabe.',
    '<b>Sportarten</b> öffnet die Übersicht der jeweiligen Sportart. Mit „+ Sportart“ legst du eigene Sportarten an.',
    'Nach links wischen über eine Tour oder Sportart → „Löschen“.',
    'Alle Eingaben speichern lokal automatisch. Über den Sync-Knopf oben rechts exportierst du deine mehrblättrige <code>Tourenbericht.xlsx</code> („Sichern“) oder lädst sie wieder („Laden“).',
  ])];
}
function viewHelp() {
  const [intro, body] = helpContent();
  return `<div class="backdrop" data-act="closeHelp"></div>
  <div class="sheet help" role="dialog" aria-label="Helpcenter">
    <div class="sheet-head"><h3>Helpcenter</h3><button class="icon-btn" data-act="closeHelp" aria-label="Schließen">✕</button></div>
    <p>${intro}</p>${body}
    <p class="muted sheet-note">${HELP_TOP}</p>
    <p class="muted sheet-note" id="appver"></p>
  </div>`;
}
function showVersion() {
  const el = $('#appver'); if (!el || !window.caches) return;
  caches.keys().then(k => { const v = k.filter(x => /^tb-v\d+$/.test(x)).sort((a, b) => parseInt(b.slice(4)) - parseInt(a.slice(4)))[0]; if (v && $('#appver')) $('#appver').textContent = `Version ${v.slice(3)}`; }).catch(() => {});
}

// =====================================================================
// Aktionen & Eingabe-Bindung
// =====================================================================
const ACTIONS = {
  openSync() { ui.sync = true; render(); },
  closeSync() { ui.sync = false; render(); },
  syncExport() { ui.sync = false; render(); exportExcel(); },
  openHelp() { ui.help = true; render(); },
  closeHelp() { ui.help = false; render(); },
  openAddPicker() { ui.addPicker = true; render(); },
  closeAddPicker() { ui.addPicker = false; render(); },
  pickSport(el) { ui.addPicker = false; go(`#/entry/new?sport=${encodeURIComponent(el.dataset.id)}`); },
  toggleRecent() { ui.recentExpanded = !ui.recentExpanded; render(); },

  setScale(el) {
    const sp = sportById(el.dataset.sp); if (!sp) return;
    sp.scale = el.dataset.sc;
    saveSports();
    render();
  },
  filterTag(el) {
    const v = el.dataset.v;
    // immer nur eine Disziplin; nochmal antippen = Alle
    ui.filterTags = !v || ui.filterTags.includes(v) ? [] : [v];
    render();
  },
  filterStyle(el) {
    const v = el.dataset.v;
    ui.filterStyles = !v || ui.filterStyles.includes(v) ? [] : [v];
    render();
  },
  openConv(el) { ui.convTable = el.dataset.sp; render(); },
  closeConv() { ui.convTable = null; render(); },
  avaOpen() { ui.avaPick = true; ui.avaSearch = ''; render(); setTimeout(() => $('.ava-search')?.focus(), 50); },
  avaClose() { ui.avaPick = false; render(); },
  avaLocate() { avaLocate(true); },
  avaToggle(el) { ui.avaFull = ui.avaFull === el.dataset.key ? null : el.dataset.key; render(); },
  avaManual() { if (form) { form.avaManual = true; render(); } },
  avaChoose(el) { avaSetRegion((avaRegions || []).find(r => r.id === el.dataset.id)); },
  chartMode(el) {
    ui.chartMode = el.dataset.m;
    render();
  },
  openEntry(el) { if (el.dataset.id) go(`#/entry/${el.dataset.id}`); },

  // Eintragsformular
  inlineDone() { commitInline(); },
  mpToggle(el) { ui.mpOpen = ui.mpOpen === el.dataset.mp ? null : el.dataset.mp; render(); },
  toggleTag(el) {
    const t = el.dataset.v;
    if (!form || !t) return;
    const sp = sportById(form.sportId);
    const on = form.tags.includes(t) ? form.tags.filter(x => x !== t) : [...form.tags, t];
    const order = sp?.tags || [];
    form.tags = on.sort((a, b) => (order.indexOf(a) + 1 || 999) - (order.indexOf(b) + 1 || 999));
    ui.mpOpen = null; // nach der Auswahl schließen; für eine weitere Disziplin erneut öffnen
    render();
  },
  setFormScale(el) {
    if (!form) return;
    const sc = el.dataset.sc;
    // Bereits eingetragene Grade in die neue Skala umrechnen
    for (const r of form.routes) {
      if (r.grade) r.grade = SCALES.convert(r.grade, r.scale || form.scale, sc);
      r.scale = sc;
    }
    form.scale = sc;
    render();
  },
  // Zurück aus einem Formular: bei ungespeicherten Werten kurz warnen
  leave(el) {
    const dirty = formDirty()
      || (sportBuilder && JSON.stringify([sportBuilder.name, sportBuilder.fields, sportBuilder.withDifficulty]) !== sportBuilder.snap)
      || (fbForm && (fbForm.text || '') !== fbForm.snap);
    if (dirty && !confirm('Nicht gespeicherte Werte gehen verloren.')) return;
    if (form?.isNew) discardGallery(form.id);
    form = null; sportBuilder = null; fbForm = null;
    go(el.dataset.href);
  },
  setChipField(el) {
    if (!form) return;
    const k = el.dataset.k, v = el.dataset.v;
    form.data[k] = form.data[k] === v ? '' : v;
    render();
  },
  toggleAspect(el) {
    if (!form) return;
    const k = el.dataset.k, v = el.dataset.v, on = parseAspects(form.data[k]);
    form.data[k] = ASPECTS.filter(a => on.includes(a) !== (a === v)).join(', ');
    render();
  },
  addRoute() {
    if (!form) return;
    const sp = sportById(form.sportId);
    const sc = activeScale(sp);
    // Grad bleibt leer, die Begehungsart der vorherigen Route wird übernommen
    const prev = form.routes[form.routes.length - 1];
    form.routes.push({ grade: '', scale: form.scale || sc, name: '', style: prev?.style || '' });
    render();
    const names = $$('#routeslist .r-name');
    if (names.length) names[names.length - 1].focus();
  },
  saveEntry() {
    if (!form) return;
    const sp = sportById(form.sportId); if (!sp) return;
    // Leere Routen ohne Grad, Name und Stil herausfiltern
    const routes = cleanRoutes(form.routes, sp);
    if (form.scale && sp.entryScale !== form.scale) { sp.entryScale = form.scale; saveJSON(LS.sports, state.sports); }
    const existing = !form.isNew ? entryById(form.id) : null;
    if (existing) {
      existing.date = form.date || isoToday();
      existing.tags = [...form.tags];
      existing.data = structuredClone(form.data);
      existing.routes = routes;
      existing.photo = form.photo || '';
    } else {
      state.entries.push({
        id: form.id,
        sportId: form.sportId,
        date: form.date || isoToday(),
        createdAt: `${form.date || isoToday()}T${hhmm(new Date())}`,
        data: structuredClone(form.data),
        tags: [...form.tags],
        routes,
        photo: form.photo || '',
      });
    }
    const savedId = form.id;
    form = null;
    saveEntries();
    toast('Tour gespeichert');
    go(`#/entry/${savedId}`);
  },
  delEntry(el) {
    const e = entryById(el.dataset.id);
    if (!e || !confirm('Diese Tour wirklich löschen?')) return;
    discardGallery(e.id);
    if (e.photo) forgetMedia(e.photo);
    const spId = e.sportId;
    state.entries = state.entries.filter(x => x.id !== e.id);
    form = null;
    saveEntries();
    toast('Tour gelöscht');
    go(`#/sport/${spId}`);
  },

  // Eigene Sportart
  sbAddField() {
    if (!sportBuilder) return;
    sportBuilder.fields.push({ key: 'f_' + uid(), label: '', type: 'text', unit: '', options: '' });
    render();
  },
  sbRemField(el) {
    if (!sportBuilder) return;
    sportBuilder.fields.splice(+el.dataset.i, 1);
    render();
  },
  sbSave() {
    if (!sportBuilder) return;
    const name = sportBuilder.name.trim();
    if (!name) return alert('Bitte einen Namen für die Sportart eingeben.');
    if (state.sports.some(s => s.name.trim().toLowerCase() === name.toLowerCase())) return alert('Es gibt bereits eine Sportart mit diesem Namen.');
    const fields = sportBuilder.fields.filter(f => f.label.trim()).map((f, i) => {
      const base = { key: f.key || `f_${i}`, label: f.label.trim(), type: f.type };
      if (f.type === 'number' && f.unit?.trim()) base.unit = f.unit.trim();
      if (f.type === 'chips') base.options = String(f.options || '').split(',').map(x => x.trim()).filter(Boolean);
      return base;
    });
    if (sportBuilder.withDifficulty) {
      fields.unshift({ key: 'schwierigkeit', label: 'Schwierigkeitsgrad', type: 'grade' });
    }
    const taken = new Set([SP_SHEET.toLowerCase(), FB_SHEET.toLowerCase(), ...state.sports.map(s => (s.sheet || s.name).toLowerCase())]);
    const id = 'sp_' + uid();
    const scaleFamily = sportBuilder.withDifficulty ? sportBuilder.scaleFamily : null;
    const sp = {
      id,
      name,
      sheet: uniqueSheet(name, taken),
      kind: 'tour',
      scaleFamily,
      scale: scaleFamily ? SCALES.FAMILIES[scaleFamily].defaultScale : '',
      tags: [],
      styles: [],
      showChart: !!sportBuilder.withDifficulty,
      created: isoToday(),
      fields,
    };
    state.sports.push(sp);
    sportBuilder = null;
    saveSports();
    toast(`„${name}“ angelegt`);
    go(`#/sport/${id}`);
  },

  // Wischen -> Löschen
  swipeDel(el) {
    const w = el.closest('.swipe'); if (!w) return;
    const { kind, id } = w.dataset;
    closeSwipe();
    if (kind === 'fb') { saveFeedback(feedbackList().filter(f => f.id !== id)); toast('Feedback gelöscht'); render(); }
    else if (kind === 'route' && form) { form.routes.splice(+w.dataset.i, 1); render(); }
    else if (kind === 'entry') {
      const e = entryById(id);
      if (!e || !confirm('Diese Tour wirklich löschen?')) return;
      discardGallery(e.id); if (e.photo) forgetMedia(e.photo);
      state.entries = state.entries.filter(x => x.id !== id);
      saveEntries(); toast('Tour gelöscht'); render();
    }
    else if (kind === 'sport') {
      const sp = sportById(id); if (!sp) return;
      const cnt = state.entries.filter(e => e.sportId === id).length;
      if (!confirm(`Sportart „${sp.name}“ wirklich löschen?\n\nAlle ${cnt} Touren dieser Sportart werden ebenfalls gelöscht.`)) return;
      state.entries.filter(e => e.sportId === id).forEach(e => { discardGallery(e.id); if (e.photo) forgetMedia(e.photo); });
      state.entries = state.entries.filter(e => e.sportId !== id);
      state.sports = state.sports.filter(s => s.id !== id);
      saveSports(); saveEntries(); toast('Sportart gelöscht'); render();
    }
  },

  // Feedback
  openFb() { if (route().parts[0] !== 'fb') ui.fbFrom = { hash: location.hash || '#/', page: pageLabel() }; go('#/fb'); },
  saveFb() {
    const text = (fbForm.text || '').trim();
    if (!text) return alert('Bitte eine Beschreibung eingeben.');
    const list = feedbackList();
    const f = fbForm.id && list.find(x => x.id === fbForm.id);
    if (f) { delete f.title; f.text = text; }
    else { const now = new Date(); list.push({ id: uid(), date: isoToday(), time: hhmm(now), page: fbForm.page, text }); }
    saveFeedback(list); fbForm = null; toast('Feedback gespeichert'); go('#/fb');
  },
  delFb() {
    if (!confirm('Dieses Feedback löschen?')) return;
    saveFeedback(feedbackList().filter(f => f.id !== fbForm.id)); fbForm = null; toast('Feedback gelöscht'); go('#/fb');
  },

  // Galerie
  openMedia(el) { viewer = { eid: el.dataset.eid, i: +el.dataset.i }; renderViewer(); },
  async openTitle(el) {
    const eid = el.dataset.eid;
    const list = await galList(eid);
    viewer = { eid, i: Math.max(0, list.findIndex(m => m.n === curTitlePhoto(eid))) };
    renderViewer();
  },
  closeMedia() { viewer = null; renderViewer(); },
  navMedia(el) { viewer.i += +el.dataset.d; renderViewer(); },
  async titleMedia() {
    const list = await galList(viewer.eid);
    setTitlePhoto(viewer.eid, list[viewer.i].n);
    toast('Als Hauptbild gesetzt');
    render(); renderViewer();
  },
  async delMedia() {
    const { eid } = viewer;
    const list = await galList(eid);
    const m = list[viewer.i];
    if (!confirm(`${m.kind === 'video' ? 'Dieses Video' : 'Dieses Foto'} löschen?`)) return;
    const rest = list.filter(x => x !== m);
    await galSave(eid, rest);
    forgetMedia(m.n);
    if (m.n === curTitlePhoto(eid)) setTitlePhoto(eid, rest.find(x => x.kind === 'image')?.n || '');
    if (!rest.length) viewer = null;
    render(); renderViewer();
  },
};

const BIND = {
  homeSportSearch(el) { ui.homeSportSearch = el.value; $('#sportlist').innerHTML = homeSportsHTML(); tlList = null; updateTimeline(); },
  rangeSlide(el) {
    // Nur Diagramm und Beschriftung neu zeichnen, damit der Regler beim Ziehen nicht ersetzt wird
    ui.range = RANGE_STEPS[+el.value] ?? 'all';
    const l = $('#rangeLbl'); if (l) l.textContent = rangeLabel();
    const sp = sportById(el.dataset.sp);
    if (sp) drawSportChart(sp, entriesOfSport(sp.id));
  },
  sportSearch(el) {
    // Seite neu aufbauen, aber Suchfeld mit Tastatur und Cursor erhalten
    ui.sportSearch = el.value;
    const pos = el.selectionStart;
    render();
    const s = $('.search[data-bind=sportSearch]');
    if (s) { s.focus({ preventScroll: true }); try { s.setSelectionRange(pos, pos); } catch {} }
  },
  formDate(el) {
    if (!form) return;
    form.date = el.value;
    // Lawinenbericht zum neuen Datum nachladen
    clearTimeout(form.avaT);
    if (/^\d{4}-\d{2}-\d{2}$/.test(el.value)) form.avaT = setTimeout(() => avaLoad(), 600);
  },
  avaSearch(el) { ui.avaSearch = el.value; const l = $('#avalist'); if (l) l.innerHTML = avaListHTML(); },
  fVal(el) { if (form) form.data[el.dataset.k] = el.value; },
  fNum(el) { if (form) form.data[el.dataset.k] = parseNum(el.value); },
  fGrade(el) { if (form) { form.data[el.dataset.k] = el.value; form.data[`${el.dataset.k}_scale`] = el.dataset.sc; } },
  rGrade(el) { if (form) { const r = form.routes[+el.dataset.i]; if (r) { r.grade = el.value; r.scale = el.dataset.sc || activeScale(sportById(form.sportId)); } } },
  rName(el) { if (form) { const r = form.routes[+el.dataset.i]; if (r) r.name = el.value; } },
  rStyle(el) { if (form) { const r = form.routes[+el.dataset.i]; if (r) r.style = el.value; } },
  sbName(el) { if (sportBuilder) sportBuilder.name = el.value; },
  sbDiff(el) { if (sportBuilder) { sportBuilder.withDifficulty = el.checked; render(); } },
  sbFamily(el) { if (sportBuilder) sportBuilder.scaleFamily = el.value; },
  sbFLabel(el) { if (sportBuilder) sportBuilder.fields[+el.dataset.i].label = el.value; },
  sbFType(el) { if (sportBuilder) { sportBuilder.fields[+el.dataset.i].type = el.value; render(); } },
  sbFUnit(el) { if (sportBuilder) sportBuilder.fields[+el.dataset.i].unit = el.value; },
  sbFOpts(el) { if (sportBuilder) sportBuilder.fields[+el.dataset.i].options = el.value; },
  fb(el) { fbForm[el.dataset.k] = el.value; },
  importFile(el) { const f = el.files && el.files[0]; el.value = ''; if (ui.sync) { ui.sync = false; render(); } if (f) importExcel(f); },
  async media(el) {
    const files = [...(el.files || [])];
    el.value = '';
    if (!files.length) return;
    toast(files.length > 1 ? `${files.length} Dateien werden gespeichert …` : 'Wird gespeichert …');
    await addMedia(el.dataset.eid, files);
    toast(files.length > 1 ? `${files.length} Dateien hinzugefügt` : 'Hinzugefügt');
    render();
  },
};

// Offene Auswahl schließen, wenn daneben getippt wird (nur DOM, damit Eingabefelder den Fokus behalten)
document.addEventListener('click', e => {
  if (!ui.mpOpen || e.target.closest('.mpick, .route-row.open')) return;
  ui.mpOpen = null;
  $$('.mpick.open, .route-row.open').forEach(m => {
    m.classList.remove('open');
    m.querySelector('.mpick-list, .r-style-list')?.remove();
    m.querySelector('[aria-expanded]')?.setAttribute('aria-expanded', 'false');
  });
}, true);

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const fn = ACTIONS[el.dataset.act];
  if (!fn) return;
  e.preventDefault();
  fn(el, e);
});
const onBind = e => { const el = e.target; const b = el.dataset && el.dataset.bind; if (b && BIND[b]) BIND[b](el, e); };
// Auswahllisten und Checkboxen nur über „change“, sonst würden sie doppelt verarbeitet
document.addEventListener('input', e => { const t = e.target; if (t.type !== 'file' && t.type !== 'checkbox' && t.type !== 'radio' && t.tagName !== 'SELECT') onBind(e); });
document.addEventListener('change', e => {
  if (e.target.type === 'file' || e.target.type === 'checkbox' || e.target.type === 'radio' || e.target.tagName === 'SELECT') onBind(e);
});

// Direkt-Bearbeiten: Tippen außerhalb des offenen Felds speichert es
document.addEventListener('click', e => {
  if (!ui.inline || e.target.closest('.inline-edit, .viewer, .sheet, .backdrop, header.top')) return;
  commitInline();
});

// Doppeltipp: Sportart umbenennen bzw. Feld eines Eintrags direkt bearbeiten
let lastTap = { key: '', t: 0 };
document.addEventListener('click', e => {
  const h = e.target.closest('[data-rename], [data-edit]'); if (!h) return;
  const now = Date.now(), key = h.dataset.rename ? 'r|' + h.dataset.rename : `e|${h.dataset.eid}|${h.dataset.edit}`;
  if (lastTap.key === key && now - lastTap.t < 450) {
    lastTap = { key: '', t: 0 };
    if (h.dataset.rename) ui.rename = h.dataset.rename;
    else { ui.inline = { id: h.dataset.eid, part: h.dataset.edit }; ui.mpOpen = null; form = null; }
    render();
  } else lastTap = { key, t: now };
});
document.addEventListener('keydown', e => {
  if (!ui.inline || !e.target.closest?.('.inline-edit')) return;
  if (e.key === 'Escape') cancelInline();
  else if (e.key === 'Enter' && e.target.tagName === 'INPUT' && !e.target.closest('.route-row')) { e.preventDefault(); e.target.dispatchEvent(new Event('input', { bubbles: true })); commitInline(); }
});
function finishRename(inp, save) {
  if (!ui.rename) return;
  const key = inp.dataset.renameIn, name = inp.value.trim();
  ui.rename = null;
  if (save && name) {
    const [kind, id] = key.split(':');
    if (kind === 'sport') {
      const sp = sportById(id);
      if (sp && sp.name !== name) {
        if (state.sports.some(s => s.id !== id && s.name.trim().toLowerCase() === name.toLowerCase())) alert('Es gibt bereits eine Sportart mit diesem Namen.');
        else {
          const taken = new Set([SP_SHEET.toLowerCase(), FB_SHEET.toLowerCase(), ...state.sports.filter(s => s.id !== id).map(s => (s.sheet || s.name).toLowerCase())]);
          sp.name = name;
          sp.sheet = uniqueSheet(name, taken);
          saveSports();
          toast('Umbenannt');
        }
      }
    }
  }
  render();
}
document.addEventListener('keydown', e => {
  const inp = e.target.closest?.('.rename-in'); if (!inp) return;
  if (e.key === 'Enter') { e.preventDefault(); finishRename(inp, true); }
  else if (e.key === 'Escape') finishRename(inp, false);
});
document.addEventListener('focusout', e => {
  if (e.target.classList?.contains('rename-in')) finishRename(e.target, true);
});

// =====================================================================
// Nach links wischen -> „Löschen“-Knopf
// =====================================================================
const SWIPE_W = 96;
let sw = null;
let openSwipe = null;
let blockClick = false;
const swipeContent = w => w.querySelector(':scope > :not(.swipe-del)');
function closeSwipe(except) {
  if (!openSwipe || openSwipe === except) return;
  const c = swipeContent(openSwipe); if (c) c.style.transform = '';
  openSwipe.classList.remove('open'); openSwipe = null;
}
function swipeStart(target, x, y) {
  sw = null;
  if (target.closest('.swipe-del, button')) return;
  const w = target.closest('.swipe');
  if (!w) return;
  if (w.dataset.kind !== 'route' && target.closest('input, select, textarea')) return;
  sw = { w, c: swipeContent(w), startX: x, startY: y, base: w === openSwipe ? -SWIPE_W : 0, dx: 0, mode: null };
}
function swipeMove(e, x, y) {
  const s = sw; if (!s) return;
  const dx = x - s.startX, dy = y - s.startY;
  if (!s.mode) {
    if (Math.abs(dx) > 10 && Math.abs(dx) > Math.abs(dy) * 1.2) { s.mode = 'h'; closeSwipe(s.w); s.w.classList.add('swiping'); }
    else if (Math.abs(dy) > 10) { sw = null; return; }
    else return;
  }
  if (e.cancelable) e.preventDefault();
  s.dx = Math.min(0, Math.max(-SWIPE_W * 1.5, s.base + dx));
  s.c.style.transform = `translateX(${s.dx}px)`;
}
function swipeEnd(e) {
  const s = sw; sw = null;
  if (!s || s.mode !== 'h') return;
  if (e && e.cancelable) e.preventDefault();
  blockClick = true; setTimeout(() => { blockClick = false; }, 400);
  s.w.classList.remove('swiping');
  if (s.dx < -SWIPE_W / 2) { s.c.style.transform = `translateX(${-SWIPE_W}px)`; s.w.classList.add('open'); openSwipe = s.w; }
  else { s.c.style.transform = ''; s.w.classList.remove('open'); if (openSwipe === s.w) openSwipe = null; }
}
document.addEventListener('touchstart', e => { if (e.touches.length === 1) swipeStart(e.target, e.touches[0].clientX, e.touches[0].clientY); else sw = null; }, { passive: true });
document.addEventListener('touchmove', e => swipeMove(e, e.touches[0].clientX, e.touches[0].clientY), { passive: false });
document.addEventListener('touchend', swipeEnd, { passive: false });
document.addEventListener('touchcancel', () => { sw = null; });
// iOS: Pinch-Zoom der ganzen App verhindern (Safari ignoriert user-scalable)
['gesturestart', 'gesturechange'].forEach(t => document.addEventListener(t, e => e.preventDefault(), { passive: false }));
document.addEventListener('mousedown', e => { if (e.button === 0) swipeStart(e.target, e.clientX, e.clientY); });
document.addEventListener('mousemove', e => { if (e.buttons & 1) swipeMove(e, e.clientX, e.clientY); });
document.addEventListener('mouseup', swipeEnd);
document.addEventListener('click', e => {
  if (e.target.closest('.swipe-del')) return;
  if (blockClick) { e.preventDefault(); e.stopPropagation(); blockClick = false; return; }
  if (openSwipe) { e.preventDefault(); e.stopPropagation(); closeSwipe(); }
}, true);

window.addEventListener('hashchange', () => {
  if (ui.inline) commitInline(false);
  ui.addPicker = false; ui.sync = false; ui.help = false; ui.mpOpen = null;
  if (ui.rename && !location.hash.includes(ui.rename.split(':')[1])) ui.rename = null;
  if (viewer) { viewer = null; renderViewer(); }
  window.scrollTo(0, 0);
  render();
  reloadIfIdle();
});
let resizeT;
window.addEventListener('resize', () => {
  clearTimeout(resizeT);
  resizeT = setTimeout(() => {
    const { parts: p } = route();
    if (p[0] === 'sport' && p[1] && $('#chart1')) {
      const sp = sportById(p[1]);
      if (sp) drawSportChart(sp, entriesOfSport(sp.id));
    }
  }, 150);
});

// =====================================================================
// Start
// =====================================================================
let pendingReload = false, reloading = false;
function reloadIfIdle() {
  if (!pendingReload || reloading || form || sportBuilder || fbForm || ui.inline || ui.rename) return;
  reloading = true;
  location.reload();
}

const AUSRICHTUNG_FIELD = { key: 'ausrichtung', label: 'Ausrichtung', type: 'chips', options: ['N', 'NO', 'O', 'SO', 'S', 'SW', 'W', 'NW'] };
const AVA_FIELDS = [{ key: 'lawinenregion', label: 'Lawinenregion', type: 'avaregion' }, { key: 'lawinenprobleme', label: 'Lawinenprobleme', type: 'text' }];

// Gespeicherte Daten an neue App-Versionen anpassen (ohne „Nicht gesichert“ auszulösen)
function migrate() {
  let sportsChanged = false, entriesChanged = false;
  for (const sp of state.sports) {
    if (sp.scale === 'uk') { sp.scale = SCALES.FAMILIES.rope.defaultScale; sportsChanged = true; }
    // Bouldern hat keine Begehungsarten mehr
    if (sp.id === 'bouldern' && (sp.styles || []).join(',') === 'Flash,Top,Projekt') { sp.styles = []; sportsChanged = true; }
    for (const f of sp.fields || []) {
      if (/^z\.\s?B\.|^optional$/i.test(f.placeholder || '')) { delete f.placeholder; sportsChanged = true; }
    }
    // Skitour: Feld „Ausrichtung“ nach den Höhenmetern
    if (sp.id === 'skitour' && !(sp.fields || []).some(f => f.key === 'ausrichtung')) {
      const at = sp.fields.findIndex(f => f.key === 'hm') + 1 || sp.fields.length;
      sp.fields.splice(at, 0, { ...AUSRICHTUNG_FIELD });
      sportsChanged = true;
    }
    // Skitour: Lawinenregion vor der LWS, Lawinenprobleme danach
    if (sp.id === 'skitour' && !(sp.fields || []).some(f => f.type === 'avaregion')) {
      const li = sp.fields.findIndex(f => f.key === 'lws');
      if (li >= 0) { sp.fields.splice(li + 1, 0, { ...AVA_FIELDS[1] }); sp.fields.splice(li, 0, { ...AVA_FIELDS[0] }); }
      else sp.fields.push({ ...AVA_FIELDS[0] }, { ...AVA_FIELDS[1] });
      sportsChanged = true;
    }
  }
  // Splitboard ist keine eigene Sportart mehr: Touren werden zu Skitouren (gleiche Felder)
  const split = sportById('splitboard');
  if (split && sportById('skitour')) {
    for (const e of state.entries) if (e.sportId === 'splitboard') { e.sportId = 'skitour'; entriesChanged = true; }
    state.sports = state.sports.filter(s => s.id !== 'splitboard');
    sportsChanged = true;
  }
  for (const e of state.entries) {
    for (const r of e.routes || []) {
      if (r.scale === 'uk') { r.grade = SCALES.convert(r.grade, 'uk', 'uiaa'); r.scale = 'uiaa'; entriesChanged = true; }
    }
  }
  if (sportsChanged) saveJSON(LS.sports, state.sports);
  if (entriesChanged) saveJSON(LS.entries, state.entries);
  const fb = feedbackList();
  if (fb.some(f => 'title' in f)) saveJSON(LS.feedback, fb.map(f => { const { title, ...rest } = f; return { ...rest, text: fbText(f) }; }));
}

function init() {
  if (typeof XLSX === 'undefined') {
    $('#app').innerHTML = `<main class="login"><h1>Tourenbuch</h1><p>Die Excel-Bibliothek konnte nicht geladen werden. Bitte die App einmal mit Internetverbindung öffnen.</p></main>`;
    return;
  }
  if (!localStorage.getItem(LS.init)) {
    state.sports = structuredClone(DEFAULT_SPORTS);
    state.entries = structuredClone(SEED_ENTRIES);
    saveJSON(LS.sports, state.sports);
    saveJSON(LS.entries, state.entries);
    localStorage.setItem(LS.init, '1');
  } else {
    state.sports = loadJSON(LS.sports, []);
    state.entries = loadJSON(LS.entries, []);
  }
  migrate();
  render();

  if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    const hadSW = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
    // Neue Version: sofort neu laden – außer es wird gerade etwas eingegeben, dann beim nächsten Seitenwechsel
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadSW) { pendingReload = true; reloadIfIdle(); } });
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') navigator.serviceWorker.getRegistration().then(r => r && r.update()).catch(() => {}); });
  }
}
init();
