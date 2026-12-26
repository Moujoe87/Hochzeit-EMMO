/**
 * Hochzeit Emeline & Moritz – Anmeldung
 *
 * Einrichten, am einfachsten so:
 *   1. script.google.com → Neues Projekt → diesen Text einfügen → speichern.
 *   2. Oben die Funktion «setup» wählen → Ausführen → Zugriff erlauben.
 *      Das Skript legt dann selbst die Tabelle «Hochzeit Anmeldung» in eurem Google Drive an.
 *      Den Link zur Tabelle zeigt das Ausführungsprotokoll unten an.
 *   3. Bereitstellen → Neue Bereitstellung → Web-App, «Ausführen als: Ich», «Zugriff: Jeder».
 * (Es funktioniert auch, wenn das Skript über Erweiterungen → Apps Script an eine Tabelle gebunden ist.)
 *
 * Das Skript macht drei Dinge:
 *   1. Es liefert der Einladungsseite die Angaben zu genau einem Gast (über dessen Link).
 *   2. Es speichert jede Antwort im Blatt «Antworten».
 *   3. Es schickt eine Anmeldebestätigung per E-Mail, vom Konto, dem diese Tabelle gehört.
 *
 * Funktionen zum Ausführen (im Skript-Editor oben auswählen → Ausführen,
 * oder in der gebundenen Tabelle im Menü «Hochzeit»):
 *   – setup: legt Tabelle und Blätter an, mit zwei Testgästen (einmalig).
 *   – makeLinks: gibt jeder Einladung einen persönlichen Link und einen WhatsApp-Link.
 */

const SHEET_GUESTS = 'Gäste';
const SHEET_ANSWERS = 'Antworten';
const SHEET_SETTINGS = 'Einstellungen';

const GUEST_HEADERS = ['Token', 'Einladung', 'Personen', 'Plätze', 'Sprache', 'Anrede', 'Zimmer mit Kinderbett',
  'Gruppen', 'Wohnort', 'Telefon (für WhatsApp)', 'Bemerkungen', 'Link', 'WhatsApp'];
const ANSWER_HEADERS = ['Zeitpunkt', 'Token', 'Einladung', 'Sprache', 'Antwort', 'Erwachsene', 'Kinder', 'Alter Kinder',
  'Namen', 'Rogaton', 'Personen Sonntag', 'Zimmer', 'E-Mail', 'Handynummer', 'Adresse', 'Nachricht', 'Daten (nicht ändern)'];
const SETTINGS = [
  ['Website-Adresse', '', 'Die Adresse der Einladungsseite, z. B. https://beispiel.github.io/hochzeit/'],
  ['Absendername', 'Emeline & Moritz', 'So erscheint der Absender der Bestätigungs-E-Mails.'],
  ['WhatsApp DE ihr', 'Hallo {name}! Wir heiraten am 2. Oktober 2027 auf La Réunion und würden uns riesig freuen, wenn ihr dabei seid. Hier ist eure persönliche Einladung: {link}', ''],
  ['WhatsApp DE du', 'Hallo {name}! Wir heiraten am 2. Oktober 2027 auf La Réunion und würden uns riesig freuen, wenn du dabei bist. Hier ist deine persönliche Einladung: {link}', ''],
  ['WhatsApp FR vous', 'Bonjour {name} ! Nous nous marions le 2 octobre 2027 à La Réunion et serions très heureux de vous avoir parmi nous. Voici votre invitation personnelle : {link}', ''],
  ['WhatsApp FR tu', 'Coucou {name} ! Nous nous marions le 2 octobre 2027 à La Réunion et serions très heureux de t’avoir parmi nous. Voici ton invitation personnelle : {link}', ''],
  ['WhatsApp Kréol', 'Bonzour {name}! Nou mari anou lo 2 oktob 2027 La Rényon. Vala out linvitasion: {link}', ''],
];

/* ---------------------------------------------------------------- menu & setup */

function setup() {
  let ss = SpreadsheetApp.getActive();
  let created = false;
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    const id = props.getProperty('SHEET_ID');
    if (id) ss = SpreadsheetApp.openById(id);
    else { ss = SpreadsheetApp.create('Hochzeit Anmeldung'); created = true; }
    props.setProperty('SHEET_ID', ss.getId());
  }
  let g = ss.getSheetByName(SHEET_GUESTS);
  if (!g) {
    g = ss.insertSheet(SHEET_GUESTS);
    g.getRange(1, 1, 1, GUEST_HEADERS.length).setValues([GUEST_HEADERS]).setFontWeight('bold');
    g.setFrozenRows(1);
    g.getRange(2, 2, 2, 10).setValues([
      ['Testfamilie', 'Test Mama; Test Papa; Test Baby (1)', 3, 'DE', 'ihr / vous', 'ja', 'Test', 'Basel', '', 'Testeinladung, später löschen'],
      ['Testgast', 'Test Gast', 2, 'DE', 'du / tu', 'nein', 'Test', 'Zürich', '', 'Testeinladung, später löschen'],
    ]);
    const lists = { 5: ['DE', 'FR', 'Kréol'], 6: ['ihr / vous', 'du / tu'], 7: ['ja', 'nein'] };
    Object.keys(lists).forEach(c => g.getRange(2, Number(c), 500, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(lists[c], true).build()));
    g.setColumnWidths(1, GUEST_HEADERS.length, 150);
    g.setColumnWidth(3, 320);
    const cols = ensureColumns_(g);
    g.getRange(2, cols.salutation, 2, 1).setValues([['Liebe Testfamilie'], ['Lieber Testgast']]);
    g.getRange(3, cols.companions).setValue('Partner/in');
  }
  ensureColumns_(g);
  let a = ss.getSheetByName(SHEET_ANSWERS);
  if (!a) {
    a = ss.insertSheet(SHEET_ANSWERS);
    a.getRange(1, 1, 1, ANSWER_HEADERS.length).setValues([ANSWER_HEADERS]).setFontWeight('bold');
    a.setFrozenRows(1);
  }
  let s = ss.getSheetByName(SHEET_SETTINGS);
  if (!s) {
    s = ss.insertSheet(SHEET_SETTINGS);
    s.getRange(1, 1, 1, 3).setValues([['Einstellung', 'Wert', 'Hinweis']]).setFontWeight('bold');
    s.getRange(2, 1, SETTINGS.length, 3).setValues(SETTINGS);
    s.setColumnWidth(1, 170);
    s.setColumnWidth(2, 520);
    s.setColumnWidth(3, 360);
    s.getRange(2, 2, SETTINGS.length, 1).setWrap(true);
  }
  if (created) {
    // a fresh spreadsheet starts with one empty sheet; remove it
    ss.getSheets().forEach(x => { if (![SHEET_GUESTS, SHEET_ANSWERS, SHEET_SETTINGS].includes(x.getName()) && x.getLastRow() === 0) ss.deleteSheet(x); });
  }
  notify_('Fertig. Die Tabelle «' + ss.getName() + '» ist bereit: ' + ss.getUrl()
    + ' Tragt dort im Blatt «Einstellungen» die Website-Adresse ein und führt dann «makeLinks» aus.');
}

function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('Hochzeit')
      .addItem('Links erstellen', 'makeLinks')
      .addSeparator()
      .addItem('Einrichten (einmalig)', 'setup')
      .addToUi();
  } catch (err) { /* not opened from a spreadsheet */ }
}

/* ---------------------------------------------------------------- spreadsheet & messages */

/** The wedding spreadsheet: the one this script is bound to, or the one setup() created. */
function book_() {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  setup();
  return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
}

/** Show a message in the spreadsheet if possible, otherwise in the execution log. */
function notify_(msg) {
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (err) { /* run from the editor: the log shows it */ }
}

/* ---------------------------------------------------------------- links */

const COMPANIONS = ['Partner/in', 'Familie', 'Partner/in und Familie'];

/** Adds the columns that came later (personal salutation, who else is invited) if they are missing. */
function ensureColumns_(sheet) {
  const add = (name, after, width, list) => {
    const head = sheet.getDataRange().getValues()[0];
    if (head.indexOf(name) !== -1) return head.indexOf(name) + 1;
    const pos = head.indexOf(after) + 1;
    sheet.insertColumnAfter(pos);
    sheet.getRange(1, pos + 1).setValue(name).setFontWeight('bold');
    sheet.setColumnWidth(pos + 1, width);
    if (list) sheet.getRange(2, pos + 1, 500, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(list, true).build());
    return pos + 1;
  };
  return {
    salutation: add('Persönliche Anrede', 'Einladung', 220),
    companions: add('Mit eingeladen', 'Plätze', 170, COMPANIONS),
  };
}

function makeLinks() {
  const base = setting_('Website-Adresse');
  if (!base) {
    notify_('Bitte zuerst im Blatt «Einstellungen» die Website-Adresse eintragen.');
    return;
  }
  const sheet = book_().getSheetByName(SHEET_GUESTS);
  ensureColumns_(sheet);
  const rows = sheet.getDataRange().getValues();
  const head = rows[0];
  const col = name => head.indexOf(name);
  let made = 0;
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    if (!String(row[col('Einladung')]).trim()) continue;
    let token = String(row[col('Token')]).trim();
    if (!token) { token = newToken_(); sheet.getRange(r + 1, col('Token') + 1).setValue(token); }
    const link = base.replace(/\/?$/, '/') + '?t=' + token;
    const g = guestFromRow_(row, head);
    const key = g.lang === 'de' ? (g.plural ? 'WhatsApp DE ihr' : 'WhatsApp DE du')
      : g.lang === 'fr' ? (g.plural ? 'WhatsApp FR vous' : 'WhatsApp FR tu') : 'WhatsApp Kréol';
    let text = setting_(key);
    if (g.salutation) {
      // «Hallo {name}!» → «Liebe Familie Meier!»; or use {anrede} in the text yourself
      text = text.replace(/^(Hallo|Hello|Bonjour|Coucou|Bonzour)\s+\{name\}/, '{anrede}');
    }
    text = text.replace('{anrede}', g.salutation || g.name).replace('{name}', g.name).replace('{link}', link);
    const phone = String(row[col('Telefon (für WhatsApp)')]).replace(/[^\d]/g, '').replace(/^00/, '');
    const wa = 'https://wa.me/' + phone + '?text=' + encodeURIComponent(text);
    sheet.getRange(r + 1, col('Link') + 1).setValue(link);
    sheet.getRange(r + 1, col('WhatsApp') + 1).setValue(wa);
    made++;
  }
  notify_(made + ' Links erstellt. Ein Klick auf den WhatsApp-Link öffnet WhatsApp mit der fertigen Nachricht.');
}

function newToken_() {
  const abc = 'abcdefghjkmnpqrstuvwxyz23456789';
  let t = '';
  for (let i = 0; i < 10; i++) t += abc.charAt(Math.floor(Math.random() * abc.length));
  return t;
}

/* ---------------------------------------------------------------- web app */

/** GET ?t=TOKEN → the data for exactly this invitation (and its last answer). */
function doGet(e) {
  const token = String((e && e.parameter && e.parameter.t) || '').trim();
  const all = readGuests_();
  const g = all.find(x => x.token && x.token === token);
  if (!g) return json_({ ok: false, error: 'unknown' });
  return json_({ ok: true, guest: publicGuest_(g, all), answer: lastAnswer_(token) });
}

/** POST {t, attend, adults, kids, reg, regCount, room, email, notes, lang} → save, confirm by e-mail. */
function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad-request' }); }
  const g = readGuests_().find(x => x.token && x.token === String(data.t || '').trim());
  if (!g) return json_({ ok: false, error: 'unknown' });

  const yes = data.attend === 'yes';
  const clean = s => String(s == null ? '' : s).slice(0, 2000);
  const answer = {
    at: new Date().toISOString(),
    attend: yes ? 'yes' : 'no',
    lang: ['de', 'fr', 'rc'].includes(data.lang) ? data.lang : g.lang,
    adults: yes ? (data.adults || []).slice(0, g.seats).map(clean) : [],
    kids: yes ? (data.kids || []).slice(0, g.seats).map(k => ({ name: clean(k.name), age: clean(k.age) })) : [],
    reg: yes && g.rogaton ? (data.reg === 'yes' ? 'yes' : 'no') : null,
    regCount: yes && g.rogaton && data.reg === 'yes' ? Math.max(0, Math.min(g.seats, Number(data.regCount) || 0)) : 0,
    room: yes && g.familyRoom ? (data.room === 'yes' ? 'yes' : 'no') : null,
    email: clean(data.email).trim(),
    phone: yes ? clean(data.phone).trim() : '',
    address: yes ? clean(data.address).trim() : '',
    notes: clean(data.notes).trim(),
  };

  if (yes && !answer.address) return json_({ ok: false, error: 'address' });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = book_().getSheetByName(SHEET_ANSWERS);
    const age = a => (a === '0' ? '<1' : a);
    sheet.appendRow([
      new Date(), g.token, g.name, { de: 'DE', fr: 'FR', rc: 'Kréol' }[answer.lang],
      yes ? 'Zusage' : 'Absage',
      answer.adults.length, answer.kids.length, answer.kids.map(k => age(k.age)).join(', '),
      answer.adults.concat(answer.kids.map(k => k.name)).join(', '),
      answer.reg === 'yes' ? 'Ja' : answer.reg === 'no' ? 'Nein' : '',
      answer.regCount || '',
      answer.room === 'yes' ? 'Ja' : answer.room === 'no' ? 'Nein' : '',
      answer.email, answer.phone, answer.address, answer.notes, JSON.stringify(answer),
    ]);
  } finally {
    lock.releaseLock();
  }

  let mailed = false;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(answer.email)) {
    try { sendConfirmation_(g, answer); mailed = true; } catch (err) { console.error(err); }
  }
  return json_({ ok: true, mailed: mailed });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------------------------------------------------------- data */

function setting_(name) {
  const s = book_().getSheetByName(SHEET_SETTINGS);
  if (!s) return '';
  const row = s.getDataRange().getValues().find(r => r[0] === name);
  return row ? String(row[1]).trim() : '';
}

function readGuests_() {
  const sheet = book_().getSheetByName(SHEET_GUESTS);
  const rows = sheet.getDataRange().getValues();
  const head = rows[0];
  return rows.slice(1).filter(r => String(r[head.indexOf('Einladung')]).trim()).map(r => guestFromRow_(r, head));
}

function guestFromRow_(row, head) {
  const v = name => String(row[head.indexOf(name)] == null ? '' : row[head.indexOf(name)]).trim();
  const members = v('Personen').split(';').map(x => x.trim()).filter(Boolean).map(x => {
    const m = x.match(/^(.*?)\s*\((\d+|kind|enfant|\?)\)\s*$/i);
    if (!m) return { n: x };
    return { n: m[1], age: /^\d+$/.test(m[2]) ? Number(m[2]) : '' };   // '' = child, age still to be chosen
  });
  const lang = /^fr/i.test(v('Sprache')) ? 'fr' : /^kr/i.test(v('Sprache')) ? 'rc' : 'de';
  const anrede = v('Anrede').toLowerCase();
  return {
    token: v('Token'),
    name: v('Einladung'),
    salutation: v('Persönliche Anrede'),
    companions: ({ 'Partner/in': 'partner', 'Familie': 'family', 'Partner/in und Familie': 'both' })[v('Mit eingeladen')] || '',
    lang: lang,
    plural: anrede ? !anrede.startsWith('du') : members.length !== 1,
    seats: Math.max(Number(v('Plätze')) || members.length || 1, members.length || 1),
    familyRoom: /^ja/i.test(v('Zimmer mit Kinderbett')),
    rogaton: true,
    groups: v('Gruppen').split(';').map(x => x.trim()).filter(Boolean),
    from: v('Wohnort'),
    members: members.length ? members : [{ n: v('Einladung') }],
  };
}

/** What the page may see: this guest, plus the first known name of others in the same groups (Swiss guests only). */
function publicGuest_(g, all) {
  const others = g.lang !== 'de' || !g.groups.length ? []
    : all.filter(o => o !== g && o.groups.some(x => g.groups.includes(x)))
      .map(o => ({   // first known name only, plus «und Familie» on the page when children come along
        name: (o.members[0] && o.members[0].n) || o.name,
        family: o.members.some(m => 'age' in m) || o.companions === 'family' || o.companions === 'both',   // children only, not couples
      }));
  return {
    id: g.token, name: g.name, salutation: g.salutation, companions: g.companions, lang: g.lang, plural: g.plural, seats: g.seats,
    familyRoom: g.familyRoom, rogaton: g.rogaton, from: g.from, members: g.members, others: others,
  };
}

function lastAnswer_(token) {
  const sheet = book_().getSheetByName(SHEET_ANSWERS);
  const rows = sheet.getDataRange().getValues();
  for (let r = rows.length - 1; r >= 1; r--) {
    if (rows[r][1] === token) {
      try { return JSON.parse(rows[r][ANSWER_HEADERS.length - 1]); } catch (err) { return null; }
    }
  }
  return null;
}

/* ---------------------------------------------------------------- confirmation e-mail */

const MAIL = {
  de: {
    subject: 'Anmeldebestätigung: Hochzeit Emeline & Moritz, 2. Oktober 2027',
    subjectNo: 'Rückmeldung erhalten: Hochzeit Emeline & Moritz, 2. Oktober 2027',
    hello: n => `Hallo ${n}`,
    yes: { pl: 'Vielen Dank für eure Anmeldung! Wir freuen uns riesig, dass ihr dabei seid. Das haben wir von euch erhalten:', sg: 'Vielen Dank für deine Anmeldung! Wir freuen uns riesig, dass du dabei bist. Das haben wir von dir erhalten:' },
    no: { pl: 'Schade, dass ihr nicht dabei sein könnt. Danke für eure Rückmeldung, wir denken an euch!', sg: 'Schade, dass du nicht dabei sein kannst. Danke für deine Rückmeldung, wir denken an dich!' },
    people: 'Personen', adults: 'Erwachsene', kids: 'Kinder (Alter)', reg: 'Rogaton (Sonntag)', room: 'Zimmer mit Kinderbett', phone: 'Handynummer', address: 'Adresse', notes: 'Nachricht',
    regYes: n => n === 1 ? 'Ja, 1 Person' : `Ja, ${n} Personen`, yesWord: 'Ja', noWord: 'Nein', under1: '<1',
    change: { pl: 'Möchtet ihr etwas ändern? Öffnet einfach wieder euren persönlichen Link:', sg: 'Möchtest du etwas ändern? Öffne einfach wieder deinen persönlichen Link:' },
    next: { pl: 'Den genauen Ablauf und die Adresse schicken wir euch später per E-Mail. Bei Fragen antwortet einfach auf diese E-Mail.', sg: 'Den genauen Ablauf und die Adresse schicken wir dir später per E-Mail. Bei Fragen antworte einfach auf diese E-Mail.' },
    bye: 'Herzliche Grüsse',
  },
  fr: {
    subject: 'Confirmation de présence : mariage d’Emeline et Moritz, 2 octobre 2027',
    subjectNo: 'Réponse bien reçue : mariage d’Emeline et Moritz, 2 octobre 2027',
    hello: n => `Bonjour ${n}`,
    yes: { pl: 'Merci pour votre réponse ! Nous sommes ravis de vous compter parmi nous. Voici ce que nous avons reçu :', sg: 'Merci pour ta réponse ! Nous sommes ravis de te compter parmi nous. Voici ce que nous avons reçu :' },
    no: { pl: 'Dommage que vous ne puissiez pas venir. Merci pour votre réponse, nous penserons à vous !', sg: 'Dommage que tu ne puisses pas venir. Merci pour ta réponse, nous penserons à toi !' },
    people: 'Personnes', adults: 'Adultes', kids: 'Enfants (âge)', reg: 'Rogaton (dimanche)', room: 'Chambre avec lit pour enfant', phone: 'Portable', address: 'Adresse', notes: 'Message',
    regYes: n => n === 1 ? 'Oui, 1 personne' : `Oui, ${n} personnes`, yesWord: 'Oui', noWord: 'Non', under1: '<1',
    change: { pl: 'Vous souhaitez modifier quelque chose ? Ouvrez simplement à nouveau votre lien personnel :', sg: 'Tu souhaites modifier quelque chose ? Ouvre simplement à nouveau ton lien personnel :' },
    next: { pl: 'Nous vous enverrons le programme et l’adresse plus tard par e-mail. Pour toute question, répondez simplement à cet e-mail.', sg: 'Nous t’enverrons le programme et l’adresse plus tard par e-mail. Pour toute question, réponds simplement à cet e-mail.' },
    bye: 'Avec toute notre affection',
  },
  rc: {
    subject: 'Nou la bien gingn out répons: mariaz Emeline ek Moritz, 2 oktob 2027',
    subjectNo: 'Nou la bien gingn out répons: mariaz Emeline ek Moritz, 2 oktob 2027',
    hello: n => `Bonzour ${n}`,
    yes: { pl: 'Mersi pou zot répons! Nou lé kontan zot i vien. Vala sak nou la gingn:', sg: 'Mersi pou out répons! Nou lé kontan ou i vien. Vala sak nou la gingn:' },
    no: { pl: 'Domaz zot i pé pa vini. Mersi pou lo répons, nou sa pans azot!', sg: 'Domaz ou i pé pa vini. Mersi pou lo répons, nou sa pans aou!' },
    people: 'Moun', adults: 'Adilt', kids: 'Marmay (laz)', reg: 'Rogaton (dimans)', room: 'Lasanm avèk li marmay', phone: 'Portab', address: 'Ladrès', notes: 'Mésaz',
    regYes: n => `Wi, ${n} moun`, yesWord: 'Wi', noWord: 'Non', under1: '<1',
    change: { pl: 'Si zot i vé sanz kékshoz, rouv zot lien ankor:', sg: 'Si ou i vé sanz kékshoz, rouv out lien ankor:' },
    next: { pl: 'Nou va anvoy azot lo progranm ek ladrès pli tar par e-mail. Si zot na in kestion, réponn zis si e-mail-la.', sg: 'Nou va anvoy aou lo progranm ek ladrès pli tar par e-mail. Si ou na in kestion, réponn zis si e-mail-la.' },
    bye: 'Gro bisou',
  },
};

function sendConfirmation_(g, a) {
  const L = MAIL[a.lang] || MAIL.de;
  const pick = v => (v && typeof v === 'object' && 'pl' in v ? (g.plural ? v.pl : v.sg) : v);
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const age = x => (String(x) === '0' ? L.under1 : String(x));
  const yes = a.attend === 'yes';
  const rows = [];
  if (yes) {
    rows.push([L.people, a.adults.concat(a.kids.map(k => `${k.name} (${age(k.age)})`)).join(', ')]);
    rows.push([L.adults, String(a.adults.length)]);
    rows.push([L.kids, a.kids.length ? `${a.kids.length} (${a.kids.map(k => age(k.age)).join(', ')})` : '0']);
    if (a.reg) rows.push([L.reg, a.reg === 'yes' ? L.regYes(a.regCount) : L.noWord]);
    if (a.room) rows.push([L.room, a.room === 'yes' ? L.yesWord : L.noWord]);
  }
  if (a.phone) rows.push([L.phone, a.phone]);
  if (a.address) rows.push([L.address, a.address]);
  if (a.notes) rows.push([L.notes, a.notes]);
  const base = setting_('Website-Adresse');
  const link = base ? base.replace(/\/?$/, '/') + '?t=' + g.token : '';
  const sender = setting_('Absendername') || 'Emeline & Moritz';
  const greet = (g.salutation ? g.salutation.replace(/[\s,!:]+$/, '') : L.hello(g.name)) + ',';

  const table = rows.length ? '<table style="border-collapse:collapse;margin:16px 0">' + rows.map(([k, v]) =>
    `<tr><td style="padding:6px 16px 6px 0;color:#51655E;vertical-align:top">${esc(k)}</td><td style="padding:6px 0;color:#132A24">${esc(v).replace(/\n/g, '<br>')}</td></tr>`).join('') + '</table>' : '';
  const html = `<div style="font-family:Helvetica,Arial,sans-serif;font-size:16px;line-height:1.55;color:#132A24;max-width:560px">
    <p style="font-family:Georgia,serif;font-size:26px;font-style:italic;color:#174F43;margin:0 0 4px">Emeline &amp; Moritz</p>
    <p style="margin:0 0 20px;color:#51655E;font-size:13px;letter-spacing:.12em;text-transform:uppercase">2.10.2027 · Saint-Paul · La Réunion</p>
    <p>${esc(greet)}</p>
    <p>${esc(pick(yes ? L.yes : L.no))}</p>
    ${table}
    ${yes && link ? `<p>${esc(pick(L.change))}<br><a href="${link}" style="color:#174F43">${link}</a></p>` : ''}
    ${yes ? `<p>${esc(pick(L.next))}</p>` : ''}
    <p>${esc(L.bye)}<br>${esc(sender)}</p>
  </div>`;
  const text = [greet, '', pick(yes ? L.yes : L.no), '', ...rows.map(([k, v]) => `${k}: ${v}`),
    '', yes && link ? pick(L.change) + '\n' + link + '\n' : '', yes ? pick(L.next) : '', '', L.bye, sender].join('\n');

  MailApp.sendEmail({ to: a.email, subject: yes ? L.subject : L.subjectNo, htmlBody: html, body: text, name: sender });
}
