/**
 * School to Campus · Geography backend
 * Paste this over the code in the existing "Untitled project" (manishikaj@gmail.com),
 * run setup() once, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone).
 *
 * Where data goes
 *  - Every registration (website or Google Form): private sheet, tab "Form Responses 1".
 *  - Public Podium sheet, tab "Podium": rows 3 and below are rebuilt from the private
 *    sheet, only for people who ticked consent. Row 2 (Dr. Jain) is never touched.
 *  - Community board posts: private sheet, tab "Board posts". Nothing appears on the
 *    website until you set Status to Approved. Tick Featured for organisations' listings.
 *  - The website reads only name, role, designation, university, photo and join date
 *    of consenting members, plus a member count per campus. Email and phone never leave
 *    the private sheet.
 */

const RESP_ID  = '1ntQsXKnBazE7UbCJ3QnsEY-wHVL13m0gN3I95scgEqM';
const RESP_TAB = 'Form Responses 1';
const POD_ID   = '1bnf8MjZeGIjI9iRUkm1fijEVUF00dTG6Wt7lDl5CL7c';
const POD_TAB  = 'Podium';
const CONSENT  = 'I agree to my name, photo, designation and university being shown on the public Podium.';
const GH_REPO  = 'manishikajain/geography';                     // photos go to its photos/ folder
const GH_SITE  = 'https://manishikajain.github.io/geography/';  // redirects to the custom domain later

// Private sheet columns (1-based)
const BOARD_TAB = 'Board posts';
const BOARD_HEAD = ['Timestamp','Type','Title','Link','Description','Name','Email','Campus or organisation','Status','Featured'];
const TYPES = ['Publication','Event','Project or field work','Job or opportunity','Product or service'];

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
    const name  = clean(d.name, 80);
    const email = clean(d.email, 120).toLowerCase();
    const uni   = clean(d.university, 150);
    const role  = d.role === 'Faculty' ? 'Faculty' : 'Student';
    if (!name || !/^\S+@\S+\.\S+$/.test(email) || !uni)
      return out({ok: false, error: 'Enter your name, a valid email and your campus.'});
    if (role === 'Faculty' && (!clean(d.department) || !clean(d.post)))
      return out({ok: false, error: 'Faculty members: add your department and post.'});

    const sh = SpreadsheetApp.openById(RESP_ID).getSheetByName(RESP_TAB);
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
  const counts = {};
  const members = [];
  rows.forEach(r => {
    counts[r.uni] = (counts[r.uni] || 0) + 1;
    if (r.consent) members.push({n: r.name, r: r.role, u: r.uni, d: designation(r), p: r.photo, t: r.time});
  });

  const pod = SpreadsheetApp.openById(POD_ID).getSheetByName(POD_TAB);
  const f = pod.getRange(2, 1, 1, 4).getValues()[0];
  const founder = {n: f[0], d: f[1], u: f[2], p: imgLink(f[3])};

  const json = JSON.stringify({ok: true, total: rows.length, counts: counts, members: members, founder: founder, posts: approvedPosts()});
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
    sh.getRange('J2:J').insertCheckboxes();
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
  sh.appendRow([new Date(), type, title, link, desc, name, email, clean(d.org, 150), 'Pending', false]);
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

/* ---------- Helpers ---------- */
function readResponses() {
  const sh = SpreadsheetApp.openById(RESP_ID).getSheetByName(RESP_TAB);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const byEmail = {};
  sh.getRange(2, 1, n, 12).getValues().forEach(v => {
    const email = String(v[C.email-1]).trim().toLowerCase();
    const name = String(v[C.name-1]).trim();
    if (!name || !email) return;
    byEmail[email] = {                                   // latest row per email wins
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
