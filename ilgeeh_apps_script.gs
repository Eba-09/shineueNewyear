/**
 * Шинэ жилийн урилгыг Google Sheets-ээс сургуулийн Gmail-ээр илгээх.
 * Нууц үг, App Password хэрэггүй: таны өөрийн аккаунтаар ажиллана.
 *
 * Тохируулах:
 *  1. Excel-ээ Google Drive руу оруулаад Google Sheets болгож нээнэ
 *     (File → Save as Google Sheets).
 *  2. Extensions → Apps Script. Тэнд байгаа кодыг устгаад энэ файлын бүх текстийг буулгана. Save.
 *  3. Хүснэгтээ refresh хийнэ. Цэсэнд "Урилга" гарч ирнэ.
 *     Эхний удаа зөвшөөрөл асууна: Continue → аккаунтаа сонгох → Allow.
 *
 * Хүснэгтийн бүтэц нь Excel-тэй ижил: "Subject:" гэсэн мөр, "Урилгын линк" орсон
 * текстийн мөр, "№" гарчигтай мөр, доор нь хүмүүс (B Тэнхим, C Нэр, D Илгээсэн эсэх,
 * E Орох эсэх, F Урилгын хэл, G Хувийн холбоос, H И-мэйл).
 *  - D баганад юм бичигдсэн ("Тийм") хүнд илгээхгүй. Илгээсэн хүнд "Тийм" гэж бичнэ.
 *  - Сургуулийн мэйл хаяг нь нэртэйгээ огт төстэй биш бол илгээхгүй саатуулна (хаяг солигдсон байж болзошгүй).
 *    Хаягаа зассаны дараа дахин илгээхэд очно. Хаяг зөв гэдэгт итгэлтэй бол № -ийг ALLOW-д нэмнэ.
 *  - F = English хүмүүст англи текст очно.
 */

const FROM_NAME = 'ММЗТ-н хамт олон';
const LINK_WORD = 'Урилгын линк';  // текст доторх линкийн байр
const LINK_TEXT = '"Цөмөөхэйн шидэт үдэш" шинэ жилийн баярын урилга';  // мэйлд линктэй харагдах текст
const SENT_MARK = 'Тийм';
const ALLOW = ['128'];  // нэртэйгээ таарахгүй ч зөв гэж баталгаажсан хаягийн № (128: sankhuu@ — Х.Шүрэнцацрал)

const EN_SUBJECT = '"The Nutcracker\'s Magical Evening" New Year Celebration Invitation';
const EN_LINK_TEXT = '"The Nutcracker\'s Magical Evening" New Year invitation';
const EN_BODY = [
  'Hello,',
  'As the pages of the calendar turn, the long-awaited New Year celebration is drawing ever closer…',
  'The time has come to share the memories and achievements of the past year, and to welcome our hopes, dreams and new beginnings together.',
  'We warmly invite you to join us for "The Nutcracker\'s Magical Evening", a New Year celebration full of joy and warmth.',
  LINK_WORD,
  'Let us proudly bid farewell to a year of hard work and dedication, and welcome the New Year with happiness, energy and inspiration.',
  'With respect, Shine Uye School',
].join('\n');

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Урилга')
    .addItem('1. Жагсаалт шалгах', 'checkList')
    .addItem('2. Өөр рүүгээ туршиж илгээх', 'sendTest')
    .addSeparator()
    .addItem('3. Илгээгээгүй бүх хүнд илгээх', 'sendEveryone')
    .addItem('Зөвхөн оролцох (1) хүмүүст илгээх', 'sendAttending')
    .addToUi();
}

function readSheet_() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const values = sheet.getDataRange().getDisplayValues();
  let subject = '', body = '', header = -1;
  values.forEach((row, i) => {
    const a = String(row[0]).trim();
    if (/^subject:/i.test(a)) subject = a.replace(/^subject:/i, '').trim();
    else if (a.indexOf(LINK_WORD) >= 0) body = a;
    else if (a === '№' && header < 0) header = i;
  });
  if (!subject || !body || header < 0) throw new Error('Гарчиг (Subject:), текст эсвэл "№" мөр олдсонгүй.');
  const people = [];
  for (let i = header + 1; i < values.length; i++) {
    const r = values[i], link = String(r[6]).trim();
    if (link.indexOf('?u=') < 0) continue;
    people.push({
      row: i + 1, no: String(r[0]).trim().replace(/\.0+$/, ''), name: String(r[2]).replace(/\s*\/.*/, '').trim(),
      sent: String(r[3]).trim() !== '', attends: String(r[4]).trim().charAt(0) === '1',
      en: /english/i.test(String(r[5])), link: link, email: String(r[7]).trim().replace(/[ ,;]+$/, ''),
    });
  }
  return { sheet, subject, body, people };
}

/* ---------- name ↔ e-mail check ---------- */
const LAT_ = {а:'a',б:'b',в:'v',г:'g',д:'d',е:'ye',ё:'yo',ж:'j',з:'z',и:'i',й:'i',к:'k',л:'l',м:'m',н:'n',о:'o',ө:'u',
  п:'p',р:'r',с:'s',т:'t',у:'u',ү:'u',ф:'f',х:'kh',ц:'ts',ч:'ch',ш:'sh',щ:'sh',ъ:'i',ы:'y',ь:'i',э:'e',ю:'yu',я:'ya'};
function similar_(a, b) {
  if (!a || !b) return 0;
  const m = Array(b.length + 1).fill(0);
  for (let i = 1; i <= a.length; i++) {
    let prev = 0;
    for (let j = 1; j <= b.length; j++) {
      const t = m[j];
      m[j] = a[i - 1] === b[j - 1] ? prev + 1 : Math.max(m[j], m[j - 1]);
      prev = t;
    }
  }
  return 2 * m[b.length] / (a.length + b.length);
}
function emailMatchesName_(p) {
  if (!/@shineue\.edu\.mn$/i.test(p.email)) return true;  // хувийн хаягийг (gmail г.м.) шалгахгүй
  const local = p.email.toLowerCase().split('@')[0].replace(/\.[a-z]{1,2}$/, '').replace(/[^a-z]/g, '');
  const latin = p.name.toLowerCase().replace(/^[^\s.]{1,2}\./, '').split('').map(c => LAT_[c] || c).join('');
  const words = latin.split(/[\s.]+/).map(w => w.replace(/[^a-z]/g, '')).filter(w => w.length > 1);
  const candidates = words.concat([words.join('')]);
  return Math.max.apply(null, candidates.map(w => similar_(w, local))) >= 0.65;
}

function pick_(people, onlyAttending) {
  const todo = [], skipped = [], held = [], seen = {};
  people.forEach(p => {
    const label = `№${p.no} ${p.name} <${p.email || '—'}>`;
    if (p.sent) return;
    let why = !/^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(p.email) ? 'мэйлгүй'
      : seen[p.email.toLowerCase()] ? 'мэйл давхардсан'
      : onlyAttending && !p.attends ? 'оролцохгүй (0)' : '';
    if (why) { skipped.push(`${label}: ${why}`); return; }
    if (ALLOW.indexOf(p.no) < 0 && !emailMatchesName_(p)) { held.push(label); return; }
    seen[p.email.toLowerCase()] = true;
    todo.push(p);
  });
  return { todo, skipped, held };
}

function build_(p, subject, body) {
  if (p.en) { subject = EN_SUBJECT; body = EN_BODY; }
  const linkText = p.en ? EN_LINK_TEXT : LINK_TEXT;
  const lines = body.replace(new RegExp('[ \\t]+' + LINK_WORD), '\n' + LINK_WORD)
    .split(/\r?\n/).map(l => l.trim()).filter(l => l);
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const link = `<a href="${esc(p.link)}" style="color:#1a0dab;text-decoration:underline">${esc(linkText)}</a>`;
  const html = '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5;color:#1c1c28;max-width:600px">'
    + lines.map(l => `<div>${l === LINK_WORD ? link : esc(l)}</div>`).join('') + '</div>';
  const plain = lines.map(l => l === LINK_WORD ? `${linkText}: ${p.link}` : l).join('\n');
  return { subject, html, plain };
}

function summary_(r) {
  const en = r.todo.filter(p => p.en).length;
  return `Илгээх: ${r.todo.length} хүн` + (en ? ` (үүнээс ${en} нь англиар)` : '')
    + (r.held.length ? `\n\nСААТУУЛСАН — мэйл нэртэйгээ таарахгүй, хүснэгтээ шалгана уу (${r.held.length}):\n${r.held.join('\n')}` : '')
    + (r.skipped.length ? `\n\nАлгасах (${r.skipped.length}):\n${r.skipped.join('\n')}` : '');
}

function checkList() {
  const { subject, people } = readSheet_();
  const sent = people.filter(p => p.sent).length;
  SpreadsheetApp.getUi().alert('Жагсаалт',
    `Гарчиг: ${subject}\nӨмнө илгээсэн ("Тийм"): ${sent} хүн\n`
    + `Өдөрт илгээх боломжтой үлдсэн тоо: ${MailApp.getRemainingDailyQuota()}\n\n` + summary_(pick_(people, false)),
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function sendTest() {
  const { subject, body, people } = readSheet_();
  const { todo } = pick_(people, false);
  if (!todo.length) throw new Error('Илгээх хүн алга.');
  const me = Session.getActiveUser().getEmail();
  const samples = [todo[0]].concat(todo.filter(p => p.en).slice(0, 1));
  samples.forEach(p => {
    const m = build_(p, subject, body);
    GmailApp.sendEmail(me, m.subject, m.plain, { htmlBody: m.html, name: FROM_NAME });
  });
  SpreadsheetApp.getUi().alert(`Туршилтын ${samples.length} мэйл (${samples.map(p => p.name).join(', ')}-ийн урилга) `
    + `зөвхөн ${me} руу очлоо. Линкийг нь дарж шалгаарай.`);
}

function sendAttending() { send_(true); }
function sendEveryone() { send_(false); }

function send_(onlyAttending) {
  const ui = SpreadsheetApp.getUi();
  const { sheet, subject, body, people } = readSheet_();
  const r = pick_(people, onlyAttending), todo = r.todo;
  if (!todo.length) { ui.alert('Илгээх хүн алга.\n\n' + summary_(r)); return; }
  if (todo.length > MailApp.getRemainingDailyQuota()) { ui.alert('Өнөөдрийн илгээх хязгаар хүрэхгүй байна. Маргааш дахин оролдоно уу.'); return; }
  if (ui.alert('Илгээх үү?', summary_(r), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const started = Date.now(), failed = [];
  let ok = 0;
  for (const p of todo) {
    if (Date.now() - started > 5 * 60 * 1000) break;  // Apps Script-ийн 6 минутын хязгаараас өмнө зогсоно
    try {
      const m = build_(p, subject, body);
      GmailApp.sendEmail(p.email, m.subject, m.plain, { htmlBody: m.html, name: FROM_NAME });
      sheet.getRange(p.row, 4).setValue(SENT_MARK);
      SpreadsheetApp.flush();
      ok++;
      Utilities.sleep(500);
    } catch (e) {
      failed.push(`№${p.no} ${p.name}: ${e.message}`);
    }
  }
  const left = todo.length - ok - failed.length;
  ui.alert('Дууслаа', `Илгээсэн: ${ok}`
    + (left ? `\nЦаг дууссан тул ${left} хүн үлдлээ. Цэснээс дахин дарж үргэлжлүүлнэ үү.` : '')
    + (failed.length ? `\nАлдаатай:\n${failed.join('\n')}` : ''), ui.ButtonSet.OK);
}
