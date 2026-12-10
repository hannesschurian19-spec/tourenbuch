'use strict';
/* Kletterskalen & Umrechnung für Klettern (Seil), Bouldern und Eisklettern */

const SCALES = (() => {
  // Kanonische Leiter für Seilklettern (jeder Eintrag = eine Schwierigkeitsstufe)
  // UIAA enthält gängige Zwischenstufen (z. B. 6+/7-, 7-/7), wie sie im Tourenbericht genutzt werden.
  const ROPE_LADDER = [
    { uiaa: '3',       fr: '3a',     yds: '5.3',    nor: '3',    uk: 'D 3a' },
    { uiaa: '3+',      fr: '3b',     yds: '5.4',    nor: '3+',   uk: 'VD 3b' },
    { uiaa: '4-',      fr: '3c',     yds: '5.4',    nor: '4-',   uk: 'VD 3c' },
    { uiaa: '4',       fr: '4a',     yds: '5.5',    nor: '4',    uk: 'S 4a' },
    { uiaa: '4+',      fr: '4b',     yds: '5.6',    nor: '4+',   uk: 'HS 4b' },
    { uiaa: '5-',      fr: '4c',     yds: '5.7',    nor: '5-',   uk: 'VS 4c' },
    { uiaa: '5',       fr: '5a',     yds: '5.8',    nor: '5',    uk: 'VS 4c' },
    { uiaa: '5+',      fr: '5b',     yds: '5.9',    nor: '5+',   uk: 'HVS 5a' },
    { uiaa: '6-',      fr: '5c',     yds: '5.10a',  nor: '5+',   uk: 'E1 5b' },
    { uiaa: '6',       fr: '6a',     yds: '5.10b',  nor: '6-',   uk: 'E1 5b' },
    { uiaa: '6+',      fr: '6a+',    yds: '5.10c',  nor: '6',    uk: 'E2 5c' },
    { uiaa: '6+/7-',   fr: '6a+/6b', yds: '5.10d',  nor: '6',    uk: 'E2 5c' },
    { uiaa: '7-',      fr: '6b',     yds: '5.10d',  nor: '6+',   uk: 'E3 5c' },
    { uiaa: '7-/7',    fr: '6b/6b+', yds: '5.11a',  nor: '6+',   uk: 'E3 6a' },
    { uiaa: '7',       fr: '6b+',    yds: '5.11b',  nor: '7-',   uk: 'E3 6a' },
    { uiaa: '7/7+',    fr: '6b+/6c', yds: '5.11b',  nor: '7-',   uk: 'E4 6a' },
    { uiaa: '7+',      fr: '6c',     yds: '5.11c',  nor: '7',    uk: 'E4 6a' },
    { uiaa: '7+/8-',   fr: '6c+',    yds: '5.11d',  nor: '7',    uk: 'E4 6b' },
    { uiaa: '8-',      fr: '6c+',    yds: '5.11d',  nor: '7+',   uk: 'E5 6b' },
    { uiaa: '8-/8',    fr: '7a',     yds: '5.12a',  nor: '7+',   uk: 'E5 6b' },
    { uiaa: '8',       fr: '7a',     yds: '5.12a',  nor: '7+',   uk: 'E5 6b' },
    { uiaa: '8/8+',    fr: '7a+',    yds: '5.12b',  nor: '8-',   uk: 'E6 6b' },
    { uiaa: '8+',      fr: '7b',     yds: '5.12c',  nor: '8',    uk: 'E6 6c' },
    { uiaa: '8+/9-',   fr: '7b/7b+', yds: '5.12c',  nor: '8',    uk: 'E6 6c' },
    { uiaa: '9-',      fr: '7b+',    yds: '5.12d',  nor: '8+',   uk: 'E7 6c' },
    { uiaa: '9-/9',    fr: '7b+/7c', yds: '5.13a',  nor: '8+',   uk: 'E7 6c' },
    { uiaa: '9',       fr: '7c',     yds: '5.13a',  nor: '9-',   uk: 'E7 6c' },
    { uiaa: '9/9+',    fr: '7c+',    yds: '5.13b',  nor: '9-',   uk: 'E8 7a' },
    { uiaa: '9+',      fr: '7c+',    yds: '5.13b',  nor: '9',    uk: 'E8 7a' },
    { uiaa: '9+/10-',  fr: '8a',     yds: '5.13c',  nor: '9',    uk: 'E8 7a' },
    { uiaa: '10-',     fr: '8a',     yds: '5.13c',  nor: '9+',   uk: 'E8 7a' },
    { uiaa: '10-/10',  fr: '8a+',    yds: '5.13d',  nor: '9+',   uk: 'E9 7a' },
    { uiaa: '10',      fr: '8b',     yds: '5.13d',  nor: '10-',  uk: 'E9 7a' },
    { uiaa: '10+',     fr: '8b+',    yds: '5.14a',  nor: '10',   uk: 'E9 7b' },
    { uiaa: '11-',     fr: '8c',     yds: '5.14b',  nor: '10+',  uk: 'E10 7b' },
    { uiaa: '11',      fr: '8c+',    yds: '5.14c',  nor: '11-',  uk: 'E10 7c' },
    { uiaa: '11+',     fr: '9a',     yds: '5.14d',  nor: '11',   uk: 'E11 7c' },
    { uiaa: '12-',     fr: '9b',     yds: '5.15b',  nor: '11+',  uk: 'E11 7c' },
    { uiaa: '12',      fr: '9c',     yds: '5.15d',  nor: '12-',  uk: 'E11 7c' },
  ];

  // Kanonische Leiter für Bouldern (Fb <-> V-Skala)
  const BOULDER_LADDER = [
    { fb: '3',   v: 'VB' },
    { fb: '4',   v: 'V0-' },
    { fb: '4+',  v: 'V0' },
    { fb: '5',   v: 'V1' },
    { fb: '5+',  v: 'V2' },
    { fb: '6A',  v: 'V3' },
    { fb: '6A+', v: 'V3' },
    { fb: '6B',  v: 'V4' },
    { fb: '6B+', v: 'V4' },
    { fb: '6C',  v: 'V5' },
    { fb: '6C+', v: 'V5' },
    { fb: '7A',  v: 'V6' },
    { fb: '7A+', v: 'V7' },
    { fb: '7B',  v: 'V8' },
    { fb: '7B+', v: 'V8' },
    { fb: '7C',  v: 'V9' },
    { fb: '7C+', v: 'V10' },
    { fb: '8A',  v: 'V11' },
    { fb: '8A+', v: 'V12' },
    { fb: '8B',  v: 'V13' },
    { fb: '8B+', v: 'V14' },
    { fb: '8C',  v: 'V15' },
    { fb: '8C+', v: 'V16' },
    { fb: '9A',  v: 'V17' },
  ];

  // Eisklettern (WI)
  const ICE_LADDER = [
    { wi: 'WI1' }, { wi: 'WI2' }, { wi: 'WI2+' },
    { wi: 'WI3' }, { wi: 'WI3+' }, { wi: 'WI4' },
    { wi: 'WI4+' }, { wi: 'WI5' }, { wi: 'WI5+' },
    { wi: 'WI6' }, { wi: 'WI6+' }, { wi: 'WI7' },
  ];

  const FAMILIES = {
    rope: {
      defaultScale: 'uiaa',
      ladder: ROPE_LADDER,
      scales: [
        { key: 'uiaa', label: 'UIAA', short: 'UIAA' },
        { key: 'fr',   label: 'Französisch', short: 'Franz.' },
        { key: 'yds',  label: 'YDS (USA)', short: 'YDS' },
        { key: 'nor',  label: 'Norwegisch', short: 'Norw.' },
        { key: 'uk',   label: 'Britisch', short: 'Brit.' },
      ],
    },
    boulder: {
      defaultScale: 'fb',
      ladder: BOULDER_LADDER,
      scales: [
        { key: 'fb', label: 'Fontainebleau', short: 'Fb' },
        { key: 'v',  label: 'V-Skala (USA)', short: 'V-Skala' },
      ],
    },
    ice: {
      defaultScale: 'wi',
      ladder: ICE_LADDER,
      scales: [
        { key: 'wi', label: 'WI-Skala', short: 'WI' },
      ],
    },
  };

  function familyForScale(scaleKey) {
    for (const [fk, fam] of Object.entries(FAMILIES)) {
      if (fam.scales.some(s => s.key === scaleKey)) return fk;
    }
    return 'rope';
  }

  function normToken(s) {
    return String(s ?? '').trim().toUpperCase().replace(/\s+/g, '');
  }

  // Parst einen Grad in der angegebenen Skala und liefert den Index auf der Leiter (oder null)
  function parseIndex(raw, scaleKey) {
    if (raw == null) return null;
    const str = String(raw).trim();
    if (!str) return null;
    const fam = FAMILIES[familyForScale(scaleKey)];
    const ladder = fam.ladder;
    const tok = normToken(str);

    // 1) Exakter Treffer in der Zielskala
    let idx = ladder.findIndex(r => normToken(r[scaleKey]) === tok);
    if (idx >= 0) return idx;

    // 2) Bei Schrägstrich-Graden (z. B. "6+/7-", "5.10a/b"): Teile einzeln parsen und mitteln
    if (str.includes('/')) {
      const parts = str.split('/').map(p => parseIndex(p.trim(), scaleKey)).filter(x => x != null);
      if (parts.length) return Math.round(parts.reduce((a, b) => a + b, 0) / parts.length);
    }

    // 3) Fallback: falls jemand z. B. "4" bei WI eingibt -> "WI4"
    if (scaleKey === 'wi' && /^\d\+?$/.test(tok)) {
      idx = ladder.findIndex(r => normToken(r.wi) === 'WI' + tok);
      if (idx >= 0) return idx;
    }
    return null;
  }

  // Alle wählbaren Grade einer Skala (ohne doppelte Werte, geordnet von leicht nach schwer)
  function gradeOptions(scaleKey) {
    const fam = FAMILIES[familyForScale(scaleKey)];
    const seen = new Set();
    const out = [];
    for (const r of fam.ladder) {
      const val = r[scaleKey];
      if (!val || seen.has(val)) continue;
      seen.add(val);
      out.push(val);
    }
    return out;
  }

  // Grad von `fromScale` nach `toScale` umrechnen
  function convert(raw, fromScale, toScale) {
    if (!raw) return '';
    if (!fromScale || fromScale === toScale) return String(raw).trim();
    const fromFam = familyForScale(fromScale);
    const toFam = familyForScale(toScale);
    if (fromFam !== toFam) return String(raw).trim();
    const idx = parseIndex(raw, fromScale);
    if (idx == null) return String(raw).trim();
    return FAMILIES[toFam].ladder[idx]?.[toScale] || String(raw).trim();
  }

  // Liefert den normierten Index (in der Skalenfamilie) zur Sortierung / Darstellung im Graphen
  function indexOf(raw, scaleKey) {
    return parseIndex(raw, scaleKey);
  }

  // Beschriftung eines Skalen-Index in der gewünschten Zielskala
  function labelAt(idx, toScale) {
    const fam = FAMILIES[familyForScale(toScale)];
    const i = Math.max(0, Math.min(fam.ladder.length - 1, Math.round(idx)));
    return fam.ladder[i]?.[toScale] || '';
  }

  return { FAMILIES, familyForScale, parseIndex, gradeOptions, convert, indexOf, labelAt };
})();
