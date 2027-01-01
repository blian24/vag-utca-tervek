/**
 * Megjegyzések automatikus mentése ebbe az egy Google-táblázatba.
 * A következő sor miatt a kód csak ezt a táblázatot érheti el, a Drive többi fájlját nem.
 * @OnlyCurrentDoc
 */

const LAPNEV = 'Megjegyzések';
const FEJLEC = ['Hol', 'Megjegyzés', 'Írva', 'Módosítva', 'Állapot', 'id', 'kod', 'ido', 'mod'];
const HELYEK = {
  GA: 'Alsó lakás, A változat', GB: 'Alsó lakás, B változat', GC: 'Alsó lakás, C változat',
  UA: 'Felső lakás, A változat', UB: 'Felső lakás, B változat', UC: 'Felső lakás, C változat',
  T1: 'Kis terasz', T2: 'Közepes terasz pergolával', T3: 'Nagy terasz', T4: 'Bal oldali terasz',
  L1: 'A és B lépcső', L2: 'C lépcső', ALT: 'Általános'
};

function lap_() {
  const t = SpreadsheetApp.getActiveSpreadsheet();
  let l = t.getSheetByName(LAPNEV);
  if (!l) {
    l = t.insertSheet(LAPNEV, 0);
    l.getRange(1, 1, 1, FEJLEC.length).setValues([FEJLEC]).setFontWeight('bold');
    l.setFrozenRows(1);
    l.setColumnWidth(1, 190).setColumnWidth(2, 480).setColumnWidths(3, 2, 150);
    l.hideColumns(6, 4);
  }
  return l;
}

function olvas_(l) {
  const n = l.getLastRow() - 1;
  if (n < 1) return [];
  return l.getRange(2, 1, n, FEJLEC.length).getValues().filter(function (s) { return s[5]; }).map(function (s) {
    const c = { id: String(s[5]), k: String(s[6]), szoveg: String(s[1]), ido: Number(s[7]), mod: Number(s[8]) };
    if (s[4] === 'törölve') c.torolt = true;
    return c;
  });
}

// Az aposztróf miatt a táblázat mindig sima szövegként kezeli, képletként soha.
function szoveg_(t) { return "'" + t; }

function sor_(c) {
  return [HELYEK[c.k], szoveg_(c.szoveg), new Date(c.ido), c.mod > c.ido ? new Date(c.mod) : '',
    c.torolt ? 'törölve' : '', szoveg_(c.id), szoveg_(c.k), c.ido, c.mod];
}

function jo_(c) {
  return !!c && typeof c.id === 'string' && /^[a-z0-9]{1,60}$/.test(c.id) && Object.prototype.hasOwnProperty.call(HELYEK, c.k) &&
    typeof c.szoveg === 'string' && c.szoveg.length <= 5000 &&
    typeof c.ido === 'number' && isFinite(c.ido) && typeof c.mod === 'number' && isFinite(c.mod);
}

function valasz_(adat) {
  return ContentService.createTextOutput(JSON.stringify(adat)).setMimeType(ContentService.MimeType.JSON);
}

// Az oldal innen olvassa a megjegyzéseket.
function doGet() {
  return valasz_(olvas_(lap_()));
}

// Az oldal ide küldi az új, módosított és törölt megjegyzéseket.
function doPost(e) {
  const zar = LockService.getScriptLock();
  zar.waitLock(20000);
  try {
    const l = lap_();
    const lista = olvas_(l);
    const hely = {};
    lista.forEach(function (c, i) { hely[c.id] = i; });
    const bejovo = JSON.parse(e.postData.contents);
    (Array.isArray(bejovo) ? bejovo : []).slice(0, 200).filter(jo_).forEach(function (c) {
      const uj = { id: c.id, k: c.k, szoveg: c.szoveg, ido: c.ido, mod: c.mod };
      if (c.torolt) uj.torolt = true;
      if (!(c.id in hely)) {
        if (lista.length >= 1000) return;
        hely[c.id] = lista.length;
        lista.push(uj);
      } else if (c.mod > lista[hely[c.id]].mod) {
        lista[hely[c.id]] = uj;
      }
    });
    if (lista.length) l.getRange(2, 1, lista.length, FEJLEC.length).setValues(lista.map(sor_));
    SpreadsheetApp.flush();
    return valasz_(lista);
  } finally {
    zar.releaseLock();
  }
}

// Egyszer futtasd le: engedélyt kér, és létrehozza a Megjegyzések lapot.
function beallitas() {
  Logger.log('Kész. A megjegyzések ide kerülnek: ' + lap_().getParent().getUrl());
}
