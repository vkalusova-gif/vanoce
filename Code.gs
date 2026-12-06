/**
 * Veroničin seznam přání – backend pro rezervace (Google Apps Script)
 *
 * Co dělá:
 *  - GET  ...exec              → vrátí jen seznam zarezervovaných přání (bez e-mailů)
 *  - POST ...exec {action:"reserve"} → uloží rezervaci, pošle potvrzovací e-mail s odkazem na zrušení
 *  - POST ...exec {action:"lookup"|"cancel", token} → zrušení rezervace z odkazu v e-mailu (odkaz vede na stránku na GitHubu)
 *
 * Rezervace se ukládají do listu „Rezervace“ v tabulce, ke které je skript připojený.
 * Tip na překvapení: tabulku po nastavení už neotvírejte – jsou v ní e-maily lidí a co kupují.
 */

const SHEET_NAME = 'Rezervace';
const PAGE_URL = 'https://vkalusova-gif.github.io/vanoce/';
const SENDER_NAME = 'Veroničin seznam přání';

/** Povolená přání a jejich varianty. Klíče musí sedět se stránkou (index.html). */
const WISHES = {
  stul: {
    tonstad: ['TONSTAD rozkládací stůl, dýha dub', 'IKEA', 'https://www.ikea.com/cz/cs/p/tonstad-rozkladaci-stul-dyha-dub-10562504/'],
    lisabo: ['LISABO stůl, dýha jasan', 'IKEA', 'https://www.ikea.com/cz/cs/p/lisabo-stul-dyha-jasan-40563776/'],
    vihals: ['VIHALS rozkládací stůl, bílá', 'IKEA', 'https://www.ikea.com/cz/cs/p/vihals-rozkladaci-stul-bila-90569097/']
  },
  slehac: { slehac: ['Ruční šlehač Concept SR3390', 'Alza', 'https://www.alza.cz/concept-sr3390-d12486773.htm'] },
  maslenka: {
    duo: ['Kameninová máslenka Duo, modrá', 'Bonami', 'https://www.bonami.cz/p/modra-kameninova-maslenka-duo-ona'],
    chocolate: ['Keramická máslenka Chocolate', 'Terrina', 'https://terrina.cz/products/keramicka-maslenka-chocolate'],
    myrtille: ['Máselnička Myrtille', 'Westwing', 'https://www.westwing.cz/myrtille-s1-butter-dish-en-26wes13631.html?simple=DEQ26WES13631-576854']
  },
  houbicka: { houbicka: ['Držák houbičky Blim Plus Battigia, Ocean Light', 'Alza', 'https://www.alza.cz/blim-plus-drzak-houbicky-battigia-ps2-310-ocean-light-d7746705.htm'] },
  naparovac: { naparovac: ['Ruční napařovač Philips 5000 Series STH5030/20, modrý', 'Alza', 'https://www.alza.cz/philips-5000-series-sth5030-20-d12585351.htm'] },
  zrcadlo: { zrcadlo: ['Zrcadlová skříňka s osvětlením, 60 cm', 'Kaufland', 'https://www.kaufland.cz/product/628671428/'] },
  svicen: { svicen: ['SILVERPÄRON svícen na 2 svíčky', 'IKEA', 'https://www.ikea.com/cz/cs/p/silverpaeron-svicen-na-2-svicky-stribrna-40574987/'] },
  palo: { palo: ['Dárkový set Očista prostoru (stojan bílý, Palo Santo „ochrana a očista“)', 'Lunith', 'https://lunith.cz/produkt/darkovy-set-ocista-prostoru/'] }
};

/* ---------- pomocné funkce ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['přání', 'varianta', 'e-mail', 'jméno', 'token', 'čas']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_() {
  const values = sheet_().getDataRange().getValues();
  values.shift();
  return values.filter(r => r[0]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/* ---------- API ---------- */

function doGet(e) {
  const p = (e && e.parameter) || {};
  return json_({ ok: true, rez: rows_().map(r => ({ key: r[0], item: r[1] })) });
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  if (body.action === 'reserve') return json_(reserve_(body));
  if (body.action === 'lookup') {
    const row = findByToken_(String(body.token || ''));
    return json_(row ? { ok: true, key: row[0], item: row[1], title: WISHES[row[0]][row[1]][0] } : { ok: false, error: 'not_found' });
  }
  if (body.action === 'cancel') return json_({ ok: cancelReservation(String(body.token || '')) });
  return json_({ ok: false, error: 'bad_request' });
}

function reserve_(b) {
  if (b.website) return { ok: true }; // past na roboty (skryté pole na stránce)
  const key = String(b.key || '');
  const item = String(b.item || '');
  const email = String(b.email || '').trim().toLowerCase().slice(0, 120);
  const name = String(b.name || '').trim().slice(0, 60);

  if (!WISHES[key] || !WISHES[key][item]) return { ok: false, error: 'unknown' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/.test(email)) return { ok: false, error: 'email' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'busy' };
  let token;
  try {
    if (rows_().some(r => r[0] === key)) return { ok: false, error: 'taken' };
    token = Utilities.getUuid();
    sheet_().appendRow([key, item, email, name, token, new Date()]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  try { sendConfirmation_(email, name, key, item, token); } catch (err) { /* rezervace platí i bez e-mailu */ }
  return { ok: true };
}

function sendConfirmation_(email, name, key, item, token) {
  const [title, shop, url] = WISHES[key][item];
  const cancelUrl = PAGE_URL + '?zrusit=' + encodeURIComponent(token);
  const hi = name ? 'Ahoj ' + esc_(name) + ',' : 'Ahoj,';
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:16px;line-height:1.5;color:#17261f;max-width:520px">' +
    '<p>' + hi + '</p>' +
    '<p>díky! Máte zarezervováno: <b>' + esc_(title) + '</b> (' + esc_(shop) + ').</p>' +
    '<p><a href="' + esc_(url) + '" style="display:inline-block;background:#d7263d;color:#fff;padding:10px 18px;border-radius:999px;text-decoration:none;font-weight:bold">Otevřít v obchodě</a></p>' +
    '<p>Ostatní na seznamu teď uvidí, že dárek už je zamluvený. Kdo ho rezervoval, se nedozví nikdo, Veronika taky ne.</p>' +
    '<p style="font-size:14px;color:#5b6b62">Jestli to nakonec nekoupíte, rezervaci prosím zrušte, ať může dárek koupit někdo jiný: ' +
    '<a href="' + esc_(cancelUrl) + '">zrušit rezervaci</a>.</p>' +
    '<p style="font-size:14px;color:#5b6b62"><a href="' + esc_(PAGE_URL) + '">Zpět na seznam přání</a></p></div>';
  MailApp.sendEmail({ to: email, subject: 'Rezervace: ' + title, htmlBody: html, name: SENDER_NAME });
}

/* ---------- zrušení rezervace (probíhá na stránce na GitHubu, ne na adrese skriptu) ---------- */

function findByToken_(token) {
  return token ? rows_().find(r => r[4] === token) : null;
}

/** Smaže rezervaci podle tokenu z e-mailu. */
function cancelReservation(token) {
  if (!token) return false;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const values = sh.getDataRange().getValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (values[i][4] === token) { sh.deleteRow(i + 1); return true; }
    }
    return false;
  } finally {
    lock.releaseLock();
  }
}

/** Spusťte jednou ručně v editoru: vytvoří list a vyžádá si oprávnění k tabulce a e-mailu. */
function setup() {
  sheet_();
  MailApp.getRemainingDailyQuota();
}
