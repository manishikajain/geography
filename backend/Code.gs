/**
 * School to Campus · Geography backend
 * Paste this over the code in the existing "Untitled project" (manishikaj@gmail.com),
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 *
 * Where data goes
 *  - Every Geography registration (website or Google Form): private sheet, tab "Geography registrations"
 *    (renamed from "Form Responses 1"; the Google Form keeps writing to it).
 *  - Main site sign-ups (www.schooltocampus.com): tab "Main site sign-ups".
 *  - Public Podium sheet, tab "Podium": rows 3 and below are rebuilt from the private
 *    sheet, only for people who ticked consent. Row 2 (Dr. Jain) is never touched.
 *  - Community board posts: private sheet, tab "Board posts". Nothing appears on the
 *    website until you set Status to Approved. Tick Featured for organisations' listings.
 *  - Championship entries: private sheet, tab "Championship entries"; Round 1 photos in a
 *    private Drive folder. Use the Status, Score and Judge notes columns to judge.
 *  - Map Monday answers: private sheet, tab "Map Monday entries". The first correct answer
 *    from someone who ticked "show my name" is shown on the site the next Monday.
 *  - Next-subject votes from the main homepage: private sheet, tab "Subject votes".
 *  - The website reads only name, role, designation, university, photo and join date
 *    of consenting members, plus a member count per campus. Email and phone never leave
 *    the private sheet.
 */

const RESP_ID  = '1ntQsXKnBazE7UbCJ3QnsEY-wHVL13m0gN3I95scgEqM';
const RESP_TAB = 'Geography registrations';   // was 'Form Responses 1'; renamed automatically
const OLD_RESP_TAB = 'Form Responses 1';
const HOME_TAB = 'Main site sign-ups';
const POD_ID   = '1bnf8MjZeGIjI9iRUkm1fijEVUF00dTG6Wt7lDl5CL7c';
const POD_TAB  = 'Podium';
const CONSENT  = 'I agree to my name, photo, designation and university being shown on the public Podium.';
const GH_REPO  = 'manishikajain/geography';                     // photos go to its photos/ folder
const GH_SITE  = 'https://manishikajain.github.io/geography/';  // redirects to the custom domain later

// Private sheet columns (1-based)
const BOARD_TAB = 'Board posts';
const BOARD_HEAD = ['Timestamp','Type','Title','Link','Description','Name','Email','Campus or organisation','Status','Featured'];
const TYPES = ['Publication','Event','Project or field work','Job or opportunity','Department or faculty session','Product or service'];

const C = {time:1,name:2,email:3,phone:4,uni:5,role:6,course:7,sdept:8,fdept:9,post:10,photo:11,consent:12};

/* ---------- One-time setup ---------- */
function setup() {
  // Remove every trigger in this project, including the old onSubmit one,
  // so nobody is ever added to the Podium twice.
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncPodium').forSpreadsheet(RESP_ID).onFormSubmit().create();
  ScriptApp.newTrigger('syncPodium').timeBased().everyHours(1).create();
  boardSheet();
  syncPodium();
  Logger.log('Setup done. Triggers: Google Form submit + hourly Podium refresh.');
}

/* ---------- Website: register ---------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return out({ok: true});                       // honeypot: bots fill this
    if (d.kind === 'post') return addPost(d);
    if (d.kind === 'vote') return addVote(d);
    if (d.kind === 'guess') return addGuess(d);
    if (d.kind === 'entry') return addEntry(d);
    if (d.kind === 'home') return addHome(d);
    const name  = clean(d.name, 80);
    const email = clean(d.email, 120).toLowerCase();
    const uni   = clean(d.university, 150);
    const role  = d.role === 'Faculty' ? 'Faculty' : 'Student';
    if (!name || !/^\S+@\S+\.\S+$/.test(email) || !uni)
      return out({ok: false, error: 'Enter your name, a valid email and your campus.'});
    if (role === 'Faculty' && (!clean(d.department) || !clean(d.post)))
      return out({ok: false, error: 'Faculty members: add your department and post.'});

    const sh = respSheet();
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const emails = sh.getRange(2, C.email, n, 1).getValues().flat()
        .map(x => String(x).trim().toLowerCase());
      if (emails.indexOf(email) !== -1)
        return out({ok: false, already: true, error: 'This email is already registered. You are already on the Podium if you gave consent.'});
    }

    let photo = '';
    if (typeof d.photo === 'string' && /^data:image\/jpeg;base64,/.test(d.photo) && d.photo.length < 400000)
      photo = savePhoto(d.photo, name);

    const row = new Array(12).fill('');
    row[C.time-1]   = new Date();
    row[C.name-1]   = name;
    row[C.email-1]  = email;
    row[C.phone-1]  = clean(d.phone, 20);
    row[C.uni-1]    = uni;
    row[C.role-1]   = role;
    row[C.course-1] = role === 'Student' ? clean(d.course, 80) : '';
    row[C.sdept-1]  = role === 'Student' ? clean(d.department, 120) : '';
    row[C.fdept-1]  = role === 'Faculty' ? clean(d.department, 120) : '';
    row[C.post-1]   = role === 'Faculty' ? clean(d.post, 80) : '';
    row[C.photo-1]  = photo;
    row[C.consent-1]= d.consent ? CONSENT : '';
    sh.appendRow(row);

    syncPodium();
    CacheService.getScriptCache().remove('pub');
    return out({ok: true, photo: photo});
  } catch (err) {
    return out({ok: false, error: 'Something went wrong. Please try again in a minute.'});
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Website: read the public Podium ---------- */
function doGet() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('pub');
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);

  const rows = readResponses();
  const counts = {}, fcounts = {};
  const members = [];
  rows.forEach(r => {
    counts[r.uni] = (counts[r.uni] || 0) + 1;
    if (r.role === 'Faculty') fcounts[r.uni] = (fcounts[r.uni] || 0) + 1;
  });
  const act = activity();
  rows.forEach(r => {
    if (r.consent) members.push({n: r.name, r: r.role, u: r.uni, d: designation(r), p: r.photo, t: r.time, b: badges(r.email, act)});
  });

  const pod = SpreadsheetApp.openById(POD_ID).getSheetByName(POD_TAB);
  const f = pod.getRange(2, 1, 1, 4).getValues()[0];
  const founder = {n: f[0], d: f[1], u: f[2], p: imgLink(f[3])};

  const json = JSON.stringify({ok: true, total: rows.length, counts: counts, fcounts: fcounts, members: members, founder: founder, posts: approvedPosts(), votes: voteCounts(), mapWinners: mapWinners()});
  cache.put('pub', json, 60);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Podium sheet: rebuilt from the private sheet ---------- */
function syncPodium() {
  const list = readResponses().filter(r => r.consent);
  const pod = SpreadsheetApp.openById(POD_ID).getSheetByName(POD_TAB);
  const last = pod.getLastRow();
  if (last >= 3) pod.getRange(3, 1, last - 2, 5).clearContent();
  if (list.length)
    pod.getRange(3, 1, list.length, 5)
       .setValues(list.map(r => [r.name, designation(r), r.uni, r.photo, '']));
}

/* ---------- Community board ---------- */
function boardSheet() {
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(BOARD_TAB);
  if (!sh) {
    sh = ss.insertSheet(BOARD_TAB);
    sh.getRange(1, 1, 1, BOARD_HEAD.length).setValues([BOARD_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('I2:I').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Pending', 'Approved', 'Rejected'], true).build());
  }
  return sh;
}

function addPost(d) {
  const title = clean(d.title, 140), desc = clean(d.description, 400), name = clean(d.name, 80);
  const email = clean(d.email, 120).toLowerCase();
  let link = clean(d.link, 400);
  if (link && !/^https?:\/\//i.test(link)) link = '';
  const type = TYPES.indexOf(d.type) !== -1 ? d.type : 'Publication';
  if (!title || desc.length < 20 || !name || !/^\S+@\S+\.\S+$/.test(email))
    return out({ok: false, error: 'Add a title, a short description, your name and a valid email.'});
  const sh = boardSheet();
  // At most 5 posts a day from one email, to keep the review queue clean.
  const n = sh.getLastRow() - 1, since = Date.now() - 864e5;
  if (n > 0) {
    const recent = sh.getRange(2, 1, n, 7).getValues()
      .filter(r => String(r[6]).toLowerCase() === email && r[0] instanceof Date && r[0].getTime() > since).length;
    if (recent >= 5) return out({ok: false, error: 'You have sent 5 posts today. Please try again tomorrow.'});
  }
  const next = sh.getRange('A:A').getValues().filter(r => r[0] !== '').length + 1;
  sh.getRange(next, 1, 1, 10).setValues([[new Date(), type, title, link, desc, name, email, clean(d.org, 150), 'Pending', false]]);
  sh.getRange(next, 10).insertCheckboxes();
  return out({ok: true});
}

function approvedPosts() {
  const sh = SpreadsheetApp.openById(RESP_ID).getSheetByName(BOARD_TAB);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues()
    .filter(r => String(r[8]).trim() === 'Approved')
    .map(r => ({t: r[0] instanceof Date ? r[0].toISOString() : '', ty: r[1], ti: r[2], l: r[3], de: r[4],
                n: r[5], o: r[7], f: r[9] === true}))
    .sort((a, b) => (b.f - a.f) || (b.t > a.t ? 1 : -1))
    .slice(0, 60);
}

/* ---------- Next-subject vote (main homepage) ---------- */
const VOTE_TAB = 'Subject votes';
const SUBJECTS = ['Environmental Science','Geology and Earth Sciences','Economics','History','Political Science','Sociology'];
function voteSheet() {
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(VOTE_TAB);
  if (!sh) { sh = ss.insertSheet(VOTE_TAB); sh.appendRow(['Updated','Voter','Subject']); sh.setFrozenRows(1); }
  return sh;
}
function addVote(d) {
  const subj = SUBJECTS.indexOf(d.subject) !== -1 ? d.subject : '';
  const voter = clean(d.voter, 40);
  if (!subj || !voter) return out({ok: false, error: 'Pick a subject.'});
  const sh = voteSheet(), n = sh.getLastRow() - 1;
  if (n > 0) {                                   // one vote per browser: moving it replaces the old one
    const ids = sh.getRange(2, 2, n, 1).getValues().flat().map(String);
    const i = ids.indexOf(voter);
    if (i !== -1) { sh.getRange(i + 2, 1, 1, 3).setValues([[new Date(), voter, subj]]); CacheService.getScriptCache().remove('pub'); return out({ok: true}); }
  }
  sh.appendRow([new Date(), voter, subj]);
  CacheService.getScriptCache().remove('pub');
  return out({ok: true});
}
function voteCounts() {
  const sh = SpreadsheetApp.openById(RESP_ID).getSheetByName(VOTE_TAB), c = {};
  if (!sh || sh.getLastRow() < 2) return c;
  sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().flat().forEach(s => { if (s) c[s] = (c[s] || 0) + 1; });
  return c;
}

/* ---------- Championship entries ---------- */
const ENTRY_TAB = 'Championship entries';
const WINDOWS = {1: ['2026-12-24T00:00:00+05:30', '2027-02-24T23:59:59+05:30'],
                 2: ['2026-12-24T00:00:00+05:30', '2027-03-27T23:59:59+05:30']};
function addEntry(d) {
  const round = d.round == 2 ? 2 : 1, now = new Date();
  if (now < new Date(WINDOWS[round][0]) || now > new Date(WINDOWS[round][1]))
    return out({ok: false, error: round === 1 ? 'Round 1 entries closed on 24 February 2027.' : 'Round 2 entries closed on 27 March 2027.'});
  const name = clean(d.name, 80), email = clean(d.email, 120).toLowerCase(), campus = clean(d.campus, 150), dept = clean(d.department, 120);
  if (!name || !/^\S+@\S+\.\S+$/.test(email)) return out({ok: false, error: 'Add your name and a valid email.'});
  const desc = String(d.description || '').trim(), words = (desc.match(/\S+/g) || []).length;
  let video = clean(d.video, 400);
  if (round === 1) {
    if (words > 300) return out({ok: false, error: 'Keep the explanation to 300 words or fewer.'});
    if (typeof d.photo !== 'string' || !/^data:image\/jpeg;base64,/.test(d.photo) || d.photo.length > 4e6) return out({ok: false, error: 'Add your photo again (JPEG or PNG).'});
  } else {
    if (!/^https?:\/\//i.test(video)) return out({ok: false, error: 'Add a video link starting with https://'});
  }
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(ENTRY_TAB);
  if (!sh) {
    sh = ss.insertSheet(ENTRY_TAB);
    sh.appendRow(['Timestamp','Round','Name','Email','Phone','Campus','Department','Faculty mentor','Landform or theory','District / local example','Location','Explanation (Round 1)','Words','Photo or video','Status','Score','Judge notes']);
    sh.setFrozenRows(1);
  }
  const n = sh.getLastRow() - 1;
  if (n > 0 && sh.getRange(2, 1, n, 4).getValues().some(r => r[1] === round && String(r[3]).toLowerCase() === email))
    return out({ok: false, error: 'You have already entered Round ' + round + '. Write to us if you need to replace your entry.'});
  let media = video;
  if (round === 1) media = saveEntryPhoto(d.photo, name + ' - ' + clean(d.landform, 60));
  sh.appendRow([new Date(), round, name, email, clean(d.phone, 20), campus, dept, clean(d.mentor, 80),
    round === 1 ? clean(d.landform, 120) : clean(d.theory, 160), round === 1 ? clean(d.district, 160) : clean(d.example, 300),
    clean(d.location, 160), round === 1 ? clean(desc, 2400) : '', round === 1 ? words : '', media, 'Received', '', '']);
  return out({ok: true});
}
// Entry photos stay private in your Drive, in a folder only you can open.
function saveEntryPhoto(dataUrl, title) {
  const props = PropertiesService.getScriptProperties();
  let folder;
  try { folder = DriveApp.getFolderById(props.getProperty('ENTRY_FOLDER_ID')); } catch (e) {
    folder = DriveApp.createFolder('School to Campus · Championship entries (private)');
    props.setProperty('ENTRY_FOLDER_ID', folder.getId());
  }
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(dataUrl.split(',')[1]), 'image/jpeg', title + '.jpg'));
  return f.getUrl();
}

/* ---------- Map Monday ---------- */
const GUESS_TAB = 'Map Monday entries';
const WEEKLY_URL = 'https://geography.schooltocampus.com/weekly.json';
function weekly() {
  const c = CacheService.getScriptCache(), hit = c.get('weekly');
  if (hit) return JSON.parse(hit);
  const txt = UrlFetchApp.fetch(WEEKLY_URL, {muteHttpExceptions: true, followRedirects: true}).getContentText();
  c.put('weekly', txt, 600);
  return JSON.parse(txt);
}
function sha256(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
function normAnswer(s) {
  return String(s || '').normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z]/g, '');
}
function addGuess(d) {
  const name = clean(d.name, 80), email = clean(d.email, 120).toLowerCase();
  if (!name || !/^\S+@\S+\.\S+$/.test(email)) return out({ok: false, error: 'Add your name and a valid email.'});
  let w; try { w = weekly(); } catch (e) { return out({ok: false, error: 'Please try again in a minute.'}); }
  const m = w.mapMonday || {};
  if (d.puzzle !== m.id) return out({ok: false, error: 'This puzzle has closed. A new one is up on the page.'});
  const correct = (m.answerHashes || []).indexOf(sha256(normAnswer(d.guess))) !== -1;
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(GUESS_TAB);
  if (!sh) { sh = ss.insertSheet(GUESS_TAB); sh.appendRow(['Timestamp','Puzzle','Name','Campus','Email','Answer','Clues used','Correct','Show name']); sh.setFrozenRows(1); }
  const n = sh.getLastRow() - 1;
  if (n > 0 && sh.getRange(2, 1, n, 8).getValues().some(r => r[1] === m.id && String(r[4]).toLowerCase() === email && r[7] === true))
    return out({ok: false, error: 'You have already answered this week. See you next Monday.'});
  sh.appendRow([new Date(), m.id, name, clean(d.campus, 120), email, clean(d.guess, 80), Number(d.clues) || 0, correct, !!d.consent]);
  CacheService.getScriptCache().remove('pub');
  return out({ok: true, correct: correct});
}
function mapWinners() {
  const sh = SpreadsheetApp.openById(RESP_ID).getSheetByName(GUESS_TAB), w = {};
  if (!sh || sh.getLastRow() < 2) return w;
  sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues()
    .filter(r => r[7] === true && r[8] === true)
    .sort((a, b) => a[0] - b[0])
    .forEach(r => { if (!w[r[1]]) w[r[1]] = r[2] + (r[3] ? ', ' + r[3] : ''); });
  return w;
}

/* ---------- Badges ----------
 * E Explorer: registered · M Map Reader: answered a Map Monday puzzle
 * F Field Geographer: Round 1 entry · T Theory Teller: Round 2 entry
 * C Contributor: a post approved on the faculty and community board
 * Matched by email; emails never leave the sheet, only the badge letters do. */
function activity() {
  const ss = SpreadsheetApp.openById(RESP_ID), a = {M: {}, F: {}, T: {}, C: {}};
  const rows = (tab, cols) => { const sh = ss.getSheetByName(tab); return sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues() : []; };
  rows(GUESS_TAB, 5).forEach(r => { const e = String(r[4]).trim().toLowerCase(); if (e) a.M[e] = 1; });
  rows(ENTRY_TAB, 4).forEach(r => { const e = String(r[3]).trim().toLowerCase(); if (e) (Number(r[1]) === 2 ? a.T : a.F)[e] = 1; });
  rows(BOARD_TAB, 9).forEach(r => { const e = String(r[6]).trim().toLowerCase(); if (e && String(r[8]).trim() === 'Approved') a.C[e] = 1; });
  return a;
}
function badges(email, a) {
  return 'E' + ['M', 'F', 'T', 'C'].filter(k => a[k][email]).join('');
}

/* ---------- Main site (www.schooltocampus.com) sign-ups ---------- */
function addHome(d) {
  const name = clean(d.name, 80), email = clean(d.email, 120).toLowerCase(), campus = clean(d.campus, 150);
  const subject = clean(d.subject, 60), role = d.role === 'Teacher' ? 'Teacher' : 'Student';
  if (!name || !/^\S+@\S+\.\S+$/.test(email)) return out({ok: false, error: 'Enter your name and a valid email.'});
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(HOME_TAB);
  if (!sh) { sh = ss.insertSheet(HOME_TAB); sh.appendRow(['Timestamp','Name','Email','Phone','Campus','Subject','Role','Interest area']); sh.setFrozenRows(1); }
  const n = sh.getLastRow() - 1;
  if (n > 0) {                                   // same email + subject: update the row instead of adding a new one
    const rows = sh.getRange(2, 1, n, 6).getValues();
    for (let i = 0; i < rows.length; i++) if (String(rows[i][2]).toLowerCase() === email && String(rows[i][5]) === subject) {
      sh.getRange(i + 2, 1, 1, 8).setValues([[new Date(), name, email, clean(d.phone, 20), campus, subject, role, clean(d.interest, 150)]]);
      return out({ok: true, again: true});
    }
  }
  sh.appendRow([new Date(), name, email, clean(d.phone, 20), campus, subject, role, clean(d.interest, 150)]);
  return out({ok: true});
}

/* ---------- Helpers ---------- */
// The registrations tab: renamed from "Form Responses 1" the first time it is used.
// Google Forms keeps writing to a renamed tab, so the form link does not break.
function respSheet() {
  const ss = SpreadsheetApp.openById(RESP_ID);
  let sh = ss.getSheetByName(RESP_TAB);
  if (!sh) { sh = ss.getSheetByName(OLD_RESP_TAB); if (sh) sh.setName(RESP_TAB); }
  return sh;
}
function readResponses() {
  const sh = respSheet();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const byEmail = {};
  sh.getRange(2, 1, n, 12).getValues().forEach(v => {
    const email = String(v[C.email-1]).trim().toLowerCase();
    const name = String(v[C.name-1]).trim();
    if (!name || !email) return;
    byEmail[email] = {                                   // latest row per email wins
      email: email,
      time: v[C.time-1] instanceof Date ? v[C.time-1].toISOString() : '',
      name: name,
      uni: String(v[C.uni-1]).trim(),
      role: String(v[C.role-1]).trim() === 'Faculty' ? 'Faculty' : 'Student',
      course: String(v[C.course-1]).trim(),
      sdept: String(v[C.sdept-1]).trim(),
      fdept: String(v[C.fdept-1]).trim(),
      post: String(v[C.post-1]).trim(),
      photo: imgLink(v[C.photo-1]),
      consent: String(v[C.consent-1]).trim() !== ''
    };
  });
  return Object.keys(byEmail).map(k => byEmail[k]);
}

function designation(r) {
  if (r.role === 'Faculty') return [r.post, r.fdept].filter(String).join(', ');
  return [r.course || 'Student', r.sdept].filter(String).join(', ');
}

// Turns Google Drive share links into links that display as images on a web page.
function imgLink(x) {
  const s = String(x || '').trim();
  if (!s) return '';
  const m = s.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]{20,})/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : s;
}

// Saves a photo to GitHub when a token is set (Project Settings > Script properties > GITHUB_TOKEN),
// otherwise to a Drive folder shared as view-only.
function savePhoto(dataUrl, name) {
  const b64 = dataUrl.split(',')[1];
  const file = Utilities.getUuid().slice(0, 12) + '.jpg';
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (token) {
    const res = UrlFetchApp.fetch('https://api.github.com/repos/' + GH_REPO + '/contents/photos/' + file, {
      method: 'put', muteHttpExceptions: true,
      headers: {Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json'},
      payload: JSON.stringify({message: 'Podium photo', content: b64})
    });
    if (res.getResponseCode() < 300) return GH_SITE + 'photos/' + file;
  }
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('PHOTO_FOLDER_ID'), folder;
  try { folder = DriveApp.getFolderById(id); } catch (e) {
    folder = DriveApp.createFolder('School to Campus · Podium photos');
    props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  }
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', name + '.jpg'));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + f.getId();
}

// Trims text and blocks spreadsheet formulas (=, +, -, @ at the start).
function clean(x, max) {
  return String(x == null ? '' : x).replace(/[\r\n\t]+/g, ' ').trim()
    .replace(/^[=+\-@]+/, '').slice(0, max || 200);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
