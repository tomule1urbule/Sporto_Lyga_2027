/**
 * Sporto Lyga 2027 – duomenų bazė Google Sheets lentelėje.
 * Įklijuokite į: Google Sheets → Plėtiniai (Extensions) → Apps Script.
 * Diegimas: Deploy → New deployment → Web app,
 *   Execute as: Me, Who has access: Anyone.
 */

const SHEET_NAME = 'Veiklos';
// Tikrosios lygos dalyviai (turi sutapti su ATHLETES_REAL programėlėje)
const ATHLETES = ['Jimiz', 'Justas', 'Dainius', 'Vyga', 'Tomas', 'Paulius', 'Kamilė', 'Eduardas', 'Mariukas', 'Erika', 'Egis'];
// Veiklų sąrašas tikrinamas programėlėje, todėl keičiant veiklas šio kodo keisti nereikia.
const HEADERS = ['id', 'athlete', 'sport', 'amount', 'date', 'note', 'createdAt', 'reactions', 'minutes', 'image'];
const REACTIONS = ['💪', '🤯', '🖕', '👍'];
// Mažiausia užskaitoma veikla (km arba min.)
const MINS = { run: 3, walk: 3, bike: 10, swim: 0.3, gym: 20, games: 20, dance: 20, hiit: 20, martial: 20, xc: 20, ski: 20, hunt: 45 };

// Reakcijos saugomos H stulpelyje: "Vardas:emoji,Vardas:emoji"
function parseReactions_(v) {
  const out = {};
  String(v || '').split(',').filter(Boolean).forEach(p => { const i = p.indexOf(':'); if (i > 0) out[p.slice(0, i)] = p.slice(i + 1); });
  return out;
}
// Žaidėjų spalvos saugomos skripto nustatymuose (p0–p17)
const COLORS_KEY = 'colors_v5'; // nauja reikšmė = visi renkasi spalvas iš naujo
function colors_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(COLORS_KEY) || '{}'); } catch (e) { return {}; } }
const CHAT_SHEET = 'Pokalbiai';
const CHAT_HEADERS = ['id', 'athlete', 'text', 'createdAt', 'likes', 'image', 'replyTo'];
// Nuotraukos saugomos atskirame lape dalimis (langelyje telpa iki 50 000 simbolių)
const IMG_SHEET = 'Nuotraukos';
const IMG_CHUNK = 45000;
function imgSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(IMG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(IMG_SHEET);
    sh.appendRow(['imageId', 'part', 'data']);
    sh.setFrozenRows(1);
    sh.getRange('A:C').setNumberFormat('@');
  }
  // Nereikalingi stulpeliai pašalinami – mažiau langelių, greitesnės kopijos
  if (sh.getMaxColumns() > 3) sh.deleteColumns(4, sh.getMaxColumns() - 3);
  return sh;
}
// Nuotrauka išsaugoma dalimis; grąžinamas jos ID
function storeImage_(image) {
  const imageId = Utilities.getUuid();
  const rows = [];
  for (let i = 0, p = 0; i < image.length; i += IMG_CHUNK, p++) rows.push([imageId, String(p), image.slice(i, i + IMG_CHUNK)]);
  const ish = imgSheet_();
  ish.getRange(ish.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  return imageId;
}
function validImage_(image, max) {
  return /^data:image\/(jpeg|png|webp);base64,/.test(image) && image.length <= max;
}
function readImage_(id) {
  // Pirma skaitomas tik trumpas imageId stulpelis, tada – tik šios nuotraukos eilutės
  const sh = imgSheet_();
  const last = sh.getLastRow();
  if (last < 2) return '';
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  let first = -1, end = -1;
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) { if (first < 0) first = i; end = i; }
  }
  if (first < 0) return '';
  const rows = sh.getRange(first + 2, 1, end - first + 1, 3).getValues().filter(r => String(r[0]) === String(id));
  rows.sort((a, b) => Number(a[1]) - Number(b[1]));
  return rows.map(r => String(r[2])).join('');
}

// ===== Naktinė atsarginė kopija =====
// Kiekvieną naktį visi lapai nukopijuojami į atskirą lentelę „Sporto Lyga atsarginės kopijos“ (saugoma 14 dienų).
// Nuotraukų lapas kopijuojamas tik sekmadieniais (jis didžiausias).
// Paleidimas kasdien 03–04 val. nustatytas per Apps Script → Triggers.
const BACKUP_DAYS = 14;
function backupNightly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const props = PropertiesService.getScriptProperties();
  let bk = null;
  const bid = props.getProperty('backup_id');
  if (bid) { try { bk = SpreadsheetApp.openById(bid); } catch (e) { bk = null; } }
  if (!bk) { bk = SpreadsheetApp.create('Sporto Lyga atsarginės kopijos'); props.setProperty('backup_id', bk.getId()); }
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH-mm');
  const photos = Utilities.formatDate(new Date(), tz, 'u') === '7' || !bk.getSheets().some(s => s.getName().slice(-IMG_SHEET.length - 1) === ' ' + IMG_SHEET);
  ss.getSheets().forEach(sh => { if (sh.getName() !== IMG_SHEET || photos) sh.copyTo(bk).setName(stamp + ' ' + sh.getName()); });
  // Seni (ir tušti pradiniai) lapai ištrinami
  const cutoff = Utilities.formatDate(new Date(Date.now() - BACKUP_DAYS * 864e5), tz, 'yyyy-MM-dd');
  bk.getSheets().forEach(s => {
    const d = s.getName().slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || d < cutoff) bk.deleteSheet(s);
  });
  return bk.getUrl();
}
function deleteImage_(id) {
  if (!id) return;
  const sh = imgSheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2); }
}

function chatSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CHAT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CHAT_SHEET);
    sh.appendRow(CHAT_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange('C:D').setNumberFormat('@');
  }
  return sh;
}

function deleteById_(sh, id) {
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = ids.length - 1; i >= 1; i--) {
    if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 1); break; }
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange('E:E').setNumberFormat('@'); // data kaip tekstas
  }
  return sh;
}

// Pastabų stulpelis (F) – paprastas tekstas, kad Sheets „5:30“ ar „10-12“ nepaverstų data. Nustatoma vieną kartą.
function noteFormat_(sh) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('note_fmt') === '1') return;
  sh.getRange('F:F').setNumberFormat('@');
  props.setProperty('note_fmt', '1');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function dateStr_(v) {
  // Lentelės (ne skripto) laiko juosta, kad data nepasislinktų per dieną
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v).replace(/^'/, '').slice(0, 10);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.img) {
    const data = readImage_(e.parameter.img);
    return json_({ ok: !!data, data: data });
  }
  const values = sheet_().getDataRange().getValues();
  values.shift();
  const entries = values.filter(r => r[0]).map(r => ({
    id: String(r[0]),
    athlete: String(r[1]),
    sport: String(r[2]),
    amount: Number(r[3]),
    date: dateStr_(r[4]),
    note: String(r[5] || ''),
    createdAt: r[6] instanceof Date ? r[6].toISOString() : String(r[6] || ''),
    reactions: parseReactions_(r[7]),
    minutes: Number(r[8]) || 0,
    image: String(r[9] || '')
  }));
  const cv = chatSheet_().getDataRange().getValues();
  cv.shift();
  const rowsAll = cv.filter(r => r[0]);
  // Senesnės žinutės: ?chatBefore=<žinutės id> – grąžinama iki 100 žinučių prieš ją (niekas netrinama)
  if (e && e.parameter && e.parameter.chatBefore) {
    const idx = rowsAll.findIndex(r => String(r[0]) === String(e.parameter.chatBefore));
    const start = idx < 0 ? 0 : Math.max(0, idx - 100);
    const older = idx < 0 ? [] : rowsAll.slice(start, idx).map(msg_);
    return json_({ ok: true, messages: older, more: start > 0 });
  }
  const messages = rowsAll.slice(-200).map(msg_);
  return json_({ ok: true, likesV: 1, reactV: 1, colorsV: 1, imgV: 1, actImgV: 1, editV: 1, replyV: 1, olderV: 1, dupV: 1, pushV: 1, chatMore: rowsAll.length > 200, colors: colors_(), entries: entries, messages: messages });
}

function msg_(r) {
  return {
    likes: String(r[4] || '').split(',').filter(Boolean),
    image: String(r[5] || ''),
    replyTo: String(r[6] || ''),
    id: String(r[0]),
    athlete: String(r[1]),
    text: String(r[2] || '').replace(/^'/, ''),
    createdAt: r[3] instanceof Date ? r[3].toISOString() : String(r[3] || '').replace(/^'/, '')
  };
}

// Dublikatai: tas pats žaidėjas, veikla, data, kiekis ir trukmė (bonusas – tas pats bonusas) neleidžiami.
// skipId – redaguojamas įrašas (su savimi nelyginamas).
function isDuplicate_(sh, body, c, skipId) {
  const last = sh.getLastRow();
  if (last < 2) return false;
  const rows = sh.getRange(2, 1, last - 1, 9).getValues();
  const bonusId = String(c.note || '').split(':')[0];
  return rows.some(r => {
    if (!r[0] || String(r[0]) === String(skipId || '') || String(r[1]) !== body.athlete || String(r[2]) !== String(body.sport)) return false;
    if (body.sport === 'bonus') return String(r[5] || '').split(':')[0] === bonusId;
    return dateStr_(r[4]) === c.date && Math.abs(Number(r[3]) - c.amount) < 1e-9 && Math.round(Number(r[8]) || 0) === Math.round(Number(c.minutes) || 0);
  });
}

// Bendras veiklos duomenų tikrinimas (pridedant ir redaguojant)
function checkEntry_(body) {
  const amount = Number(body.amount);
  const date = String(body.date || '');
  if (ATHLETES.indexOf(body.athlete) < 0) return { error: 'athlete' };
  if (!/^[a-z]{2,12}$/.test(String(body.sport))) return { error: 'sport' };
  if (!(amount > 0) || amount > 720) return { error: 'amount' };
  if (MINS[body.sport] != null && amount < MINS[body.sport] - 1e-9) return { error: 'too_short' };
  // Ateities datų neleidžiama (lentelės laiko juosta – Europe/Vilnius)
  const today = Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { error: 'date' };
  if (date > today) return { error: 'future' };
  // Veiklą galima registruoti tik per 2 dienas (+1 d. atsarga dėl laiko juostų)
  const earliest = Utilities.formatDate(new Date(Date.now() - 3 * 864e5), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  if (body.sport !== 'bonus' && date < earliest) return { error: 'late' };
  const minutes = Number(body.minutes) || '';
  if (minutes !== '' && (minutes < 1 || minutes > 720)) return { error: 'minutes' };
  return { amount: amount, date: date, minutes: minutes, note: String(body.note || '').slice(0, 80) };
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }

  const lock = LockService.getScriptLock();
  // Jei kita užklausa užstrigo – grąžinama aiški klaida, o ne tuščias atsakymas
  if (!lock.tryLock(20000)) return json_({ ok: false, error: 'busy' });
  try {
    const sh = sheet_();

    if (body.action === 'add') {
      const c = checkEntry_(body);
      if (c.error) return json_({ ok: false, error: c.error });
      if (isDuplicate_(sh, body, c, '')) return json_({ ok: false, error: 'duplicate' });
      const amount = c.amount, date = c.date, minutes = c.minutes;
      const id = Utilities.getUuid();
      const image = String(body.image || '');
      if (image && !validImage_(image, 400000)) return json_({ ok: false, error: 'image' });
      // Rankiniam bonusui (žingsniai, alus) nuotrauka privaloma
      if (body.sport === 'bonus' && !image) return json_({ ok: false, error: 'photo' });
      const imageId = image ? storeImage_(image) : '';
      // I stulpelis – trukmė minutėmis (nuotolio veikloms), J – veiklos nuotraukos ID
      noteFormat_(sh);
      sh.appendRow([id, body.athlete, body.sport, amount, date, c.note, new Date().toISOString(), '', minutes, imageId]);
      return json_({ ok: true, id: id, image: imageId });
    }

    if (body.action === 'edit') {
      // Redaguoti galima tik savo veiklą (ne bonusą)
      const c = checkEntry_(body);
      if (c.error) return json_({ ok: false, error: c.error });
      if (body.sport === 'bonus') return json_({ ok: false, error: 'sport' });
      if (isDuplicate_(sh, body, c, body.id)) return json_({ ok: false, error: 'duplicate' });
      const ids = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (String(ids[i][0]) !== String(body.id)) continue;
        if (String(ids[i][1]) !== body.athlete) return json_({ ok: false, error: 'forbidden' });
        const row = i + 1;
        const oldImg = String(sh.getRange(row, 10).getValue() || '');
        if (String(sh.getRange(row, 3).getValue()) === 'bonus') return json_({ ok: false, error: 'sport' });
        let imageId = oldImg;
        const image = String(body.image || '');
        if (image) {
          if (!validImage_(image, 400000)) return json_({ ok: false, error: 'image' });
          imageId = storeImage_(image);
          deleteImage_(oldImg);
        } else if (body.removeImage) {
          deleteImage_(oldImg);
          imageId = '';
        }
        noteFormat_(sh);
        sh.getRange(row, 3, 1, 4).setValues([[body.sport, c.amount, c.date, c.note]]);
        sh.getRange(row, 9, 1, 2).setValues([[c.minutes, imageId]]);
        return json_({ ok: true, id: String(body.id), image: imageId });
      }
      return json_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'chat') {
      const text = String(body.text || '').trim().slice(0, 500);
      if (ATHLETES.indexOf(body.athlete) < 0) return json_({ ok: false, error: 'athlete' });
      const image = String(body.image || '');
      if (image && !validImage_(image, 1500000)) return json_({ ok: false, error: 'image' });
      if (!text && !image) return json_({ ok: false, error: 'text' });
      const id = Utilities.getUuid();
      const imageId = image ? storeImage_(image) : '';
      const replyTo = /^[\w-]{1,64}$/.test(String(body.replyTo || '')) ? String(body.replyTo) : '';
      // C ir D stulpeliai suformatuoti kaip tekstas, todėl Sheets jų nepaverčia formule ar data; G – į kurią žinutę atsakoma
      chatSheet_().appendRow([id, body.athlete, text, new Date().toISOString(), '', imageId, replyTo]);
      chatChanged_();
      return json_({ ok: true, id: id, image: imageId });
    }

    if (body.action === 'recap') {
      // Savaitės apžvalga: viena per savaitę, tik už praėjusią savaitę, ne anksčiau nei pirmadienį 8:00 (Vilniaus laiku)
      const week = String(body.week || ''), text = String(body.text || '').trim().slice(0, 2000);
      const isRec = body.kind === 'records';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(week) || text.indexOf(isRec ? '🏆' : '📊') !== 0) return json_({ ok: false, error: 'bad' });
      const tz = 'Europe/Vilnius', now = new Date();
      const dow = Number(Utilities.formatDate(now, tz, 'u')), hour = Number(Utilities.formatDate(now, tz, 'H'));
      const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
      const d = new Date(today + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() - (dow - 1) - 7);
      const prev = Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
      if (week !== prev || (dow === 1 && hour < 8)) return json_({ ok: false, error: 'week' });
      const csh = chatSheet_(), id = (isRec ? 'records-' : 'recap-') + week;
      const ids = csh.getRange(1, 1, csh.getLastRow(), 1).getValues().map(r => String(r[0]));
      if (ids.indexOf(id) >= 0) return json_({ ok: true, id: id, exists: true });
      csh.appendRow([id, 'Sporto Lyga', text, new Date().toISOString(), '', '', '']);
      chatChanged_();
      return json_({ ok: true, id: id });
    }

    if (body.action === 'like') {
      // Patiktukai saugomi E stulpelyje kaip vardų sąrašas, atskirtas kableliais
      if (ATHLETES.indexOf(body.athlete) < 0) return json_({ ok: false, error: 'athlete' });
      const csh = chatSheet_();
      const ids = csh.getRange(1, 1, csh.getLastRow(), 1).getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (String(ids[i][0]) === String(body.id)) {
          const cell = csh.getRange(i + 1, 5);
          let names = String(cell.getValue() || '').split(',').filter(Boolean);
          names = names.filter(n => n !== body.athlete);
          if (body.on) names.push(body.athlete);
          cell.setValue(names.join(','));
          return json_({ ok: true, likes: names });
        }
      }
      return json_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'react') {
      if (ATHLETES.indexOf(body.athlete) < 0) return json_({ ok: false, error: 'athlete' });
      const emoji = String(body.emoji || '');
      if (emoji && REACTIONS.indexOf(emoji) < 0) return json_({ ok: false, error: 'emoji' });
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (String(ids[i][0]) === String(body.id)) {
          const cell = sh.getRange(i + 1, 8);
          const r = parseReactions_(cell.getValue());
          delete r[body.athlete];
          if (emoji) r[body.athlete] = emoji;
          cell.setValue(Object.keys(r).map(n => n + ':' + r[n]).join(','));
          return json_({ ok: true, reactions: r });
        }
      }
      return json_({ ok: false, error: 'not_found' });
    }

    if (body.action === 'color') {
      if (ATHLETES.indexOf(body.athlete) < 0) return json_({ ok: false, error: 'athlete' });
      const color = String(body.color || '');
      if (!/^p\d{1,2}$/.test(color) || Number(color.slice(1)) > 17) return json_({ ok: false, error: 'color' });
      const all = colors_();
      for (const n in all) { if (n !== body.athlete && all[n] === color) return json_({ ok: false, error: 'taken' }); }
      all[body.athlete] = color;
      PropertiesService.getScriptProperties().setProperty(COLORS_KEY, JSON.stringify(all));
      return json_({ ok: true, colors: all });
    }

    if (body.action === 'pushSub') {
      // Telefono priminimų žetonas (Firebase) – vienas žetonas priklauso tik vienam žaidėjui
      if (ATHLETES.indexOf(body.athlete) < 0) return json_({ ok: false, error: 'athlete' });
      const token = String(body.token || '');
      if (token.length < 20 || token.length > 4096) return json_({ ok: false, error: 'token' });
      savePushToken_(body.athlete, token, String(body.platform || '').slice(0, 12));
      return json_({ ok: true });
    }

    if (body.action === 'pushUnsub') {
      removePushToken_(String(body.token || ''), 'programėlė: ' + String(body.reason || 'nenurodyta').slice(0, 20) + (body.athlete ? ' (' + String(body.athlete).slice(0, 20) + ')' : ''));
      return json_({ ok: true });
    }

    if (body.action === 'deleteChat') {
      const csh = chatSheet_();
      const last = csh.getLastRow();
      if (last >= 2) {
        const rows = csh.getRange(2, 1, last - 1, 6).getValues();
        for (const r of rows) { if (String(r[0]) === String(body.id)) { deleteImage_(r[5]); break; } }
      }
      deleteById_(csh, body.id);
      return json_({ ok: true });
    }

    if (body.action === 'delete') {
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (String(ids[i][0]) === String(body.id)) {
          const img = sh.getMaxColumns() >= 10 ? String(sh.getRange(i + 1, 10).getValue() || '') : '';
          sh.deleteRow(i + 1);
          deleteImage_(img);
          break;
        }
      }
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'action' });
  } finally {
    lock.releaseLock();
  }
}


// ===== Priminimai telefone (Firebase Cloud Messaging) =====
// Nustatymas (vieną kartą):
//  1. Project Settings → Script Properties: FCM_SERVICE_ACCOUNT = visas Firebase paslaugos paskyros JSON failo turinys.
//  2. Paleisti installPushTriggers() – sukuria rytinį (08–09 val.), vakarinį (20–21 val.) ir Pokalbių (kas minutę) paleidimą.
//  3. Patikrinti: įsijungus priminimus telefone, paleisti testPush().
const PUSH_SHEET = 'Pranešimai';
const PUSH_HEADERS = ['athlete', 'token', 'platform', 'updatedAt'];
const SEASON_START = '2027-01-01', SEASON_END = '2027-03-31';
const PUSH_TZ = 'Europe/Vilnius';
// Bonusų dienos (turi sutapti su BONUSES_REAL programėlėje). Kelių dienų bonusui priminimas – pirmą dieną.
const PUSH_BONUSES = [
  { date: '2027-01-01', pts: 5,  title: 'Naujametinis startas',      text: 'Bent 45 min. veiklos šiandien – ir +5 taškai.' },
  { date: '2027-01-13', pts: 5,  title: 'Laisvės gynėjų žingsniai',  text: 'Surink 13 000 žingsnių ir pasižymėk programėlėje.' },
  { date: '2027-01-22', pts: 5,  title: 'Alus už Žalgirį',           text: 'Žalgiris–Virtus. Išgerk alaus už pergalę ir pasižymėk 🍺' },
  { date: '2027-02-14', pts: 10, title: 'Dvigubas Valentinas',       text: '2 skirtingos veiklos šiandien – +10 taškų.' },
  { date: '2027-02-16', pts: 10, title: '16K žingsnių Lietuvai',     text: 'Surink 16 000 žingsnių ir pasižymėk programėlėje.' },
  { date: '2027-02-27', pts: 10, title: 'Baseino savaitgalis',       text: 'Šiandien arba rytoj nuplauk bent 1 km – +10 taškų.' },
  { date: '2027-03-11', pts: 10, title: 'Laisvės 90 minučių',        text: 'Viena veikla 90+ min. – +10 taškų.' },
  { date: '2027-03-31', pts: 10, title: 'Foto finišas',              text: 'Paskutinė diena! 30 000 žingsnių – +10 taškų.' }
];
// Vakaro priminimai: po 3 dienų be veiklos, tada nuo 5-os dienos – kasdien. Kuo ilgiau, tuo „griežčiau“.
function dienu_(n) { const a = n % 10, b = n % 100; return (a === 1 && b !== 11) ? 'diena' : (a >= 2 && a <= 9 && (b < 12 || b > 19)) ? 'dienos' : 'dienų'; }
const IDLE_MSGS = {
  3:  ['💤 Sporto Lyga', 'Jau 3 dienos be veiklos. Vakarinis pasivaikščiojimas irgi skaičiuojasi 😉'],
  5:  ['😐 Sporto Lyga', '5 dienos be taškų. Lentelė pradeda tave pamiršti.'],
  6:  ['😬 Sporto Lyga', '6 dienos. Net sofa jau prašo pertraukos nuo tavęs.'],
  7:  ['🚨 Sporto Lyga', 'Visa savaitė be sporto. Kiti renka taškus, tu – dulkes.'],
  8:  ['📉 Sporto Lyga', '8 dienos. Tavo vieta lentelėje krenta greičiau nei tavo pulsas.'],
  9:  ['🧟 Sporto Lyga', '9 dienos. Ar dar gyvas? Įrodyk – bent 3 km šiandien.'],
  10: ['☠️ Sporto Lyga', '10 dienų. Tavo 20 € jau dalinamas kitiems.']
};
const IDLE_LATE = [
  ['💸 Sporto Lyga', 'Jau {n} {d}. Kiti tave jau vadina lygos rėmėju.'],
  ['🛋️ Sporto Lyga', 'Jau {n} {d}. Sofa tave oficialiai įsivaikino.'],
  ['👀 Sporto Lyga', 'Jau {n} {d}. Pokalbiuose jau kalbama apie tave.'],
  ['⌚ Sporto Lyga', 'Jau {n} {d}. Laikrodis ieško naujo šeimininko.']
];
// Grąžina [antraštė, tekstas] arba null, jei tą dieną priminimo nėra
function idleMsg_(gap) {
  if (gap < 3 || gap === 4) return null;
  if (IDLE_MSGS[gap]) return IDLE_MSGS[gap];
  const m = IDLE_LATE[(gap - 11) % IDLE_LATE.length];
  return [m[0], m[1].replace('{n}', gap).replace('{d}', dienu_(gap))];
}

function pushSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PUSH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PUSH_SHEET);
    sh.appendRow(PUSH_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange('A:D').setNumberFormat('@');
  }
  return sh;
}
function pushRows_() {
  const sh = pushSheet_(), last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, 4).getValues().map((r, i) => ({ row: i + 2, athlete: String(r[0]), token: String(r[1]) }));
}
function savePushToken_(athlete, token, platform) {
  const sh = pushSheet_();
  const hit = pushRows_().find(r => r.token === token);
  const vals = [[athlete, token, platform, new Date().toISOString()]];
  if (hit) sh.getRange(hit.row, 1, 1, 4).setValues(vals);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setValues(vals);
}
// reason – kodėl ištrinama (įrašoma į lapą „Pranešimų žurnalas“, kad būtų aišku, kodėl žaidėjas nebegauna pranešimų)
function removePushToken_(token, reason) {
  if (!token) return;
  const sh = pushSheet_();
  const hits = pushRows_().filter(r => r.token === token);
  hits.reverse().forEach(r => sh.deleteRow(r.row));
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let lg = ss.getSheetByName(PUSH_LOG_SHEET);
    if (!lg) { lg = ss.insertSheet(PUSH_LOG_SHEET); lg.appendRow(['laikas', 'žaidėjas', 'priežastis', 'žetonas']); lg.setFrozenRows(1); }
    const when = Utilities.formatDate(new Date(), PUSH_TZ, 'yyyy-MM-dd HH:mm:ss');
    lg.appendRow([when, hits.map(r => r.athlete).join(', ') || '(nebuvo sąraše)', String(reason || '?'), token.slice(0, 12) + '…']);
    if (lg.getLastRow() > 300) lg.deleteRows(2, lg.getLastRow() - 300);
  } catch (e) { console.log('Žurnalo klaida: ' + e); }
}
const PUSH_LOG_SHEET = 'Pranešimų žurnalas';

// Prieigos raktas Firebase siuntimui (iš paslaugos paskyros, saugomas 50 min.)
function fcmAuth_() {
  const sa = JSON.parse(PropertiesService.getScriptProperties().getProperty('FCM_SERVICE_ACCOUNT') || 'null');
  if (!sa || !sa.private_key || !sa.client_email || !sa.project_id) throw new Error('Trūksta FCM_SERVICE_ACCOUNT nustatymo');
  const cache = CacheService.getScriptCache();
  let token = cache.get('fcm_token');
  if (!token) {
    const now = Math.floor(Date.now() / 1000);
    const enc = o => Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, '');
    const head = enc({ alg: 'RS256', typ: 'JWT' });
    const claim = enc({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 });
    const sig = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(head + '.' + claim, sa.private_key)).replace(/=+$/, '');
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
      method: 'post', muteHttpExceptions: true,
      payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: head + '.' + claim + '.' + sig }
    });
    const j = JSON.parse(res.getContentText());
    if (!j.access_token) throw new Error('Firebase prisijungimas nepavyko: ' + res.getContentText());
    token = j.access_token;
    cache.put('fcm_token', token, 3000);
  }
  return { token: token, project: sa.project_id };
}
// Išsiunčia priminimą visiems nurodyto žaidėjo telefonams. Negaliojantys žetonai ištrinami.
// extra – papildomi duomenys pranešimui (pvz., Pokalbių žinutės); phones – jau perskaitytas telefonų sąrašas (nebūtina)
function sendPushTo_(athlete, title, body, tag, extra, phones) {
  const auth = fcmAuth_();
  let sent = 0;
  (phones || pushRows_()).filter(r => r.athlete === athlete).forEach(r => {
    const res = UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + auth.project + '/messages:send', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + auth.token },
      payload: JSON.stringify({ message: { token: r.token,
        data: Object.assign({ title: title, body: body, tag: tag || 'sl27', url: './' }, extra || {}),
        webpush: { headers: { Urgency: 'high', TTL: '43200' } } } })
    });
    const code = res.getResponseCode();
    if (code === 200) sent++;
    // Ištrinamas tik tikrai nebegaliojantis žetonas (ne bet kokia klaida)
    else if (code === 404 || /UNREGISTERED|registration token is not a valid/i.test(res.getContentText())) removePushToken_(r.token, 'Firebase: ' + code + ' ' + (res.getContentText().match(/UNREGISTERED|not a valid/i) || [''])[0]);
    else console.log('FCM klaida ' + code + ': ' + res.getContentText());
  });
  return sent;
}
function pushDay_(offset) {
  return Utilities.formatDate(new Date(Date.now() + (offset || 0) * 864e5), PUSH_TZ, 'yyyy-MM-dd');
}
function dayGap_(a, b) { return Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5); }

// Rytas (08–09 val.): bonuso dienos priminimas visiems, kurie įsijungė priminimus
function pushMorning() {
  const today = pushDay_(0);
  const b = PUSH_BONUSES.find(x => x.date === today);
  if (!b) return 0;
  const names = [...new Set(pushRows_().map(r => r.athlete))];
  let n = 0;
  names.forEach(a => { n += sendPushTo_(a, '⭐ Bonuso diena: ' + b.title + ' (+' + b.pts + ')', b.text, 'bonus-' + b.date); });
  return n;
}
// Vakaras (20–21 val.): priminimas po 3 dienų be veiklos, nuo 5-os dienos – kasdien
function pushEvening() {
  const today = pushDay_(0);
  if (today <= SEASON_START || today > SEASON_END) return 0;
  const sh = sheet_(), last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 2, last - 1, 4).getValues(); // athlete, sport, amount, date
  const lastDay = {};
  rows.forEach(r => {
    const a = String(r[0]), d = dateStr_(r[3]);
    if (String(r[1]) === 'bonus' || d < SEASON_START || d > today) return;
    if (!lastDay[a] || d > lastDay[a]) lastDay[a] = d;
  });
  const names = [...new Set(pushRows_().map(r => r.athlete))];
  const before = Utilities.formatDate(new Date(Date.parse(SEASON_START + 'T12:00:00Z') - 864e5), 'UTC', 'yyyy-MM-dd');
  let n = 0;
  names.forEach(a => {
    const gap = dayGap_(lastDay[a] || before, today);
    const msg = idleMsg_(gap);
    if (!msg) return;
    n += sendPushTo_(a, msg[0], msg[1], 'idle');
  });
  return n;
}
// Paleisti vieną kartą iš redaktoriaus: sukuria kasdienius paleidimus (seni ištrinami)
function installPushTriggers() {
  ScriptApp.getProjectTriggers().filter(t => ['pushMorning', 'pushEvening', 'pushChat'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('pushMorning').timeBased().everyDays(1).atHour(8).inTimezone(PUSH_TZ).create();
  ScriptApp.newTrigger('pushEvening').timeBased().everyDays(1).atHour(20).inTimezone(PUSH_TZ).create();
  ScriptApp.newTrigger('pushChat').timeBased().everyMinutes(1).create();
  console.log('Paleidimai sukurti: 08 ir 20 val., Pokalbiai – kas minutę.');
  return 'ok';
}
// ===== Pranešimai apie naujas žinutes Pokalbiuose =====
// Paleidžiama kas minutę: visos per tą minutę atsiradusios žinutės (ir suplanuotos, kurių laikas atėjo)
// sujungiamos į vieną pranešimą kiekvienam žaidėjui. Savo žinučių žaidėjas negauna.
const CHAT_PUSH_KEY = 'chat_push_ts';
function chatLine_(m) {
  let t = String(m.text || '').replace(/^'/, '').split('\n').map(x => x.trim()).filter(Boolean)[0] || '';
  if (m.image) t = t ? '📷 ' + t : '📷 Nuotrauka';
  return t.length > 110 ? t.slice(0, 107) + '…' : t;
}
// Kad paleidimas kas minutę neišnaudotų „Google“ dienos limito (90 min. per parą), lapas skaitomas tik kai yra ko ieškoti:
//  - įrašyta nauja žinutė (chat_dirty), atėjo suplanuotos žinutės laikas (chat_next)
//  - arba praėjo 10 min. nuo paskutinio skaitymo (žinutės, įrašytos tiesiai į lapą).
const CHAT_RESCAN_MS = 10 * 60e3;
function chatChanged_() { PropertiesService.getScriptProperties().setProperty('chat_dirty', '1'); }
function pushChat() {
  const props = PropertiesService.getScriptProperties();
  const st = props.getProperties(), t0 = Date.now(), next = Number(st.chat_next || 0);
  if (st.chat_dirty !== '1' && !(next && next <= t0) && t0 - Number(st[CHAT_PUSH_KEY] || 0) < CHAT_RESCAN_MS) return 0;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 0;
  let fresh = [], now = Date.now(), upcoming = 0;
  try {
    // Skaitoma su tuo pačiu užraktu kaip ir įrašymas – kad žinutė nepraslystų tarp dviejų paleidimų
    const since = Number(props.getProperty(CHAT_PUSH_KEY) || 0);
    props.setProperties({ [CHAT_PUSH_KEY]: String(now), chat_dirty: '0', chat_next: '0' });
    if (!since) return 0;                       // pirmas paleidimas: senų žinučių nesiunčiam
    const from = Math.max(since, now - 6 * 3600e3); // jei paleidimai buvo sustoję – ne senesnės nei 6 val.
    const sh = chatSheet_(), last = sh.getLastRow();
    if (last < 2) return 0;
    sh.getRange(2, 1, last - 1, 6).getValues().forEach(r => {
      if (!r[0]) return;
      const t = r[3] instanceof Date ? r[3].getTime() : Date.parse(String(r[3] || '').replace(/^'/, ''));
      if (t > now && (!upcoming || t < upcoming)) upcoming = t;
      if (t > from && t <= now) fresh.push({ t: t, athlete: String(r[1]), text: String(r[2] || ''), image: String(r[5] || '') });
    });
    if (upcoming) props.setProperty('chat_next', String(upcoming));
  } finally { lock.releaseLock(); }
  if (!fresh.length) return 0;
  fresh.sort((a, b) => a.t - b.t);
  const phones = pushRows_(), names = [...new Set(phones.map(r => r.athlete))];
  let n = 0;
  names.forEach(a => {
    const mine = fresh.filter(m => m.athlete !== a);
    if (!mine.length) return;
    const lines = mine.map(m => m.athlete + ': ' + chatLine_(m)).slice(-6);
    const one = mine.length === 1 ? mine[0] : null;
    const title = one ? '💬 ' + one.athlete : '💬 ' + mine.length + ' naujos žinutės';
    const body = one ? chatLine_(one) : lines.join('\n');
    n += sendPushTo_(a, title, body, 'chat', { kind: 'chat', n: String(mine.length), lines: JSON.stringify(lines), who: one ? one.athlete : '', text: one ? chatLine_(one) : '', url: './#chat' }, phones);
  });
  return n;
}
// Testas: pavyzdiniai pranešimai apie žinutes (tik Tomui) – viena žinutė, tada dar dvi (susijungia į „3 naujos žinutės“)
function testChat() {
  const a = { athlete: 'Jimiz', text: 'Kas rytoj ryte bėga 10 km? 🏃' };
  let n = sendPushTo_('Tomas', '💬 Jimiz', chatLine_(a), 'chat', { kind: 'chat', n: '1', lines: JSON.stringify(['Jimiz: ' + chatLine_(a)]), who: 'Jimiz', text: chatLine_(a), url: './#chat' });
  Utilities.sleep(4000);
  const l = ['Vyga: Aš! 7:30 prie Santakos', 'Erika: 📷 Nuotrauka'];
  n += sendPushTo_('Tomas', '💬 2 naujos žinutės', l.join('\n'), 'chat', { kind: 'chat', n: '2', lines: JSON.stringify(l), who: '', text: '', url: './#chat' });
  console.log('Išsiųsta pranešimų: ' + n);
  return n;
}

// Testas: išsiunčia priminimą tik Tomui
function testPush() {
  const n = sendPushTo_('Tomas', '🔔 Sporto Lyga', 'Priminimai veikia! ✅', 'test');
  console.log('Išsiųsta į ' + n + ' įrenginį(-ius).');
  return n;
}

// Testas: tikrų lygos priminimų pavyzdžiai (tik Tomui) – 2 bonuso rytai ir vakaro priminimas
function testExamples() {
  const b1 = PUSH_BONUSES[0], b2 = PUSH_BONUSES[2];
  let n = sendPushTo_('Tomas', '⭐ Bonuso diena: ' + b1.title + ' (+' + b1.pts + ')', b1.text, 'bonus-' + b1.date);
  Utilities.sleep(3000);
  n += sendPushTo_('Tomas', '⭐ Bonuso diena: ' + b2.title + ' (+' + b2.pts + ')', b2.text, 'bonus-' + b2.date);
  Utilities.sleep(3000);
  n += sendPushTo_('Tomas', idleMsg_(3)[0], idleMsg_(3)[1], 'idle');
  console.log('Išsiųsta pranešimų: ' + n);
  return n;
}

// Testas: visi priminimų tipai (tik Tomui) – visi 8 bonusų rytai ir visi vakaro priminimai
function testAll() {
  let n = 0;
  PUSH_BONUSES.forEach(b => { n += sendPushTo_('Tomas', '⭐ Bonuso diena: ' + b.title + ' (+' + b.pts + ')', b.text, 'bonus-' + b.date); Utilities.sleep(1500); });
  [3, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14].forEach(g => { const m = idleMsg_(g); n += sendPushTo_('Tomas', m[0], m[1], 'idle-' + g); Utilities.sleep(1500); });
  console.log('Išsiųsta pranešimų: ' + n);
  return n;
}

// Testas kitam žaidėjui: 4 pavyzdžiai (pakeisk vardą TEST_TO)
const TEST_TO = 'Jimiz';
function testPlayer() {
  const b1 = PUSH_BONUSES[0], b2 = PUSH_BONUSES[2];
  let n = sendPushTo_(TEST_TO, '🔔 Sporto Lyga', 'Priminimai veikia! ✅', 'test'); Utilities.sleep(2000);
  n += sendPushTo_(TEST_TO, '⭐ Bonuso diena: ' + b1.title + ' (+' + b1.pts + ')', b1.text, 'bonus-' + b1.date); Utilities.sleep(2000);
  n += sendPushTo_(TEST_TO, '⭐ Bonuso diena: ' + b2.title + ' (+' + b2.pts + ')', b2.text, 'bonus-' + b2.date); Utilities.sleep(2000);
  n += sendPushTo_(TEST_TO, idleMsg_(3)[0], idleMsg_(3)[1], 'idle');
  console.log(TEST_TO + ': išsiųsta pranešimų ' + n);
  return n;
}
