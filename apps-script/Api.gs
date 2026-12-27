/** @OnlyCurrentDoc */
// Сайт time.alcorithm.co → ця таблиця. Лише читання.
// Сторінка на сайті зашифрована, даних у ній немає. Ключ і дані цей код віддає
// тільки на дійсний вхід Google власника таблиці.
// Розгортання: Веб-застосунок, «Виконувати як» = я, «Хто має доступ» = усі
// («усі», щоб сайт міг надіслати запит; далі пускає лише перевірка нижче).

const SITE_TAB = '_сайт';   // C1 = Client ID, C2 = ключ сторінки, C3 = пошта власника, C4 = підписи графіка (JSON)
const DATA_TAB = '_дані';   // A = день, B = хвилини за проєктами (JSON)

function doGet() { return json_({ ok: true }); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return json_({ error: 'bad_request' }); }
  try {
    const who = checkGoogleToken_(req && req.token);
    if (!who.ok) return json_({ error: 'auth', why: who.why });
    if (req.op === 'open') return json_({ key: siteCell_('C2'), data: data_() });
    return json_({ error: 'bad_op' });
  } catch (x) {
    return json_({ error: 'failed' });
  }
}

function data_() {
  const out = JSON.parse(siteCell_('C4'));
  out.min = { low: {}, base: {}, high: {} };
  const sh = SpreadsheetApp.getActive().getSheetByName(DATA_TAB);
  sh.getDataRange().getDisplayValues().forEach(r => {
    if (!/^\d{4}-\d\d-\d\d$/.test(r[0])) return;
    const d = JSON.parse(r[1]);
    ['low', 'base', 'high'].forEach(b => { out.min[b][r[0]] = d[b] || {}; });
  });
  return out;
}

// Підпис і строк токена перевіряє Google; тут — що він виданий для цього сайту і належить власникові.
function checkGoogleToken_(token) {
  if (typeof token !== 'string' || token.length < 100 || token.length > 4096) return { ok: false, why: 'no_token' };
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return { ok: false, why: 'invalid' };
  const t = JSON.parse(r.getContentText());
  const clientId = siteCell_('C1'), owner = siteCell_('C3').toLowerCase();
  if (!clientId || t.aud !== clientId) return { ok: false, why: 'aud' };
  if (t.iss !== 'accounts.google.com' && t.iss !== 'https://accounts.google.com') return { ok: false, why: 'iss' };
  if (String(t.email_verified) !== 'true') return { ok: false, why: 'email' };
  if (!owner || String(t.email || '').toLowerCase() !== owner) return { ok: false, why: 'not_owner' };
  if (!(Number(t.exp) > Math.floor(Date.now() / 1000))) return { ok: false, why: 'expired' };
  return { ok: true };
}

function siteCell_(a1) {
  return String(SpreadsheetApp.getActive().getSheetByName(SITE_TAB).getRange(a1).getValue() || '').trim();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
