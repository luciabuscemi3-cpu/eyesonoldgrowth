var ORG_NAME = 'Eyes on Old Growth';

var ARCHIVE_EMAIL = 'eyesonoldgrowthcommunications@proton.me';

var DAILY_EMAIL_LIMIT = 80;

var ALLOWED_RECIPIENT_DOMAIN = 'leg.bc.ca';

var TIMEZONE = 'America/Vancouver';

function doGet() {
  return out_({ ok: true, message: 'Eyes on Old Growth forms are running.' });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var d = JSON.parse(e.postData.contents);
    if (d.website) return out_({ ok: true });
    if (d.type === 'newsletter') return out_(handleNewsletter_(d));
    if (d.type === 'rsvp')       return out_(handleRsvp_(d));
    if (d.type === 'mla')        return out_(handleMla_(d));
    return out_({ ok: false, error: 'Unknown form.' });
  } catch (err) {
    return out_({ ok: false, error: 'Something went wrong on our end.' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function handleNewsletter_(d) {
  var email = line_(d.email, 200).toLowerCase();
  if (!emailOk_(email)) return { ok: false, error: 'Please enter a valid email address.' };
  addSubscriber_(email, line_(d.name, 100), line_(d.source, 40) || 'website');
  return { ok: true };
}

function addSubscriber_(email, name, source) {
  var sh = sheet_('Newsletter', ['Date', 'Email', 'Name', 'Where they signed up']);
  var last = sh.getLastRow();
  if (last > 1) {
    var existing = sh.getRange(2, 2, last - 1, 1).getValues();
    for (var i = 0; i < existing.length; i++) {
      if (String(existing[i][0]).toLowerCase() === email) return;
    }
  }
  sh.appendRow([now_(), safe_(email), safe_(name), safe_(source)]);
}

function handleRsvp_(d) {
  var name = line_(d.name, 100), email = line_(d.email, 200).toLowerCase();
  if (!name) return { ok: false, error: 'Please enter your name.' };
  if (!emailOk_(email)) return { ok: false, error: 'Please enter a valid email address.' };
  var sh = sheet_('RSVPs', ['Date', 'Event', 'Event date', 'Name', 'Email', 'Number attending', 'Notes', 'Joined newsletter']);
  var people = Math.max(1, Math.min(50, parseInt(d.people, 10) || 1));
  sh.appendRow([
    now_(), safe_(line_(d.eventTitle, 200)), safe_(line_(d.eventDate, 20)),
    safe_(name), safe_(email), people, safe_(text_(d.notes, 1000)), d.subscribe ? 'Yes' : 'No'
  ]);
  if (d.subscribe) addSubscriber_(email, name, 'RSVP');
  return { ok: true };
}

function handleMla_(d) {
  var name = line_(d.name, 100), email = line_(d.email, 200).toLowerCase();
  var postal = line_(d.postal, 10).toUpperCase();
  var mlaName = line_(d.mlaName, 120), mlaEmail = line_(d.mlaEmail, 200).toLowerCase();
  var subject = line_(d.subject, 200) || "Please protect B.C.'s old-growth forests";
  var body = text_(d.body, 8000);

  if (!name) return { ok: false, error: 'Please enter your name.' };
  if (!emailOk_(email)) return { ok: false, error: 'Please enter a valid email address.' };
  if (!body) return { ok: false, error: 'The letter is empty.' };
  if (!emailOk_(mlaEmail) || mlaEmail.split('@')[1] !== ALLOWED_RECIPIENT_DOMAIN) {
    return { ok: false, error: 'bad-recipient' };
  }

  var sh = sheet_('MLA Letters', ['Date', 'Name', 'Email', 'Postal code', 'MLA', 'MLA email', 'Subject', 'Copy sent to them', 'Joined newsletter', 'Status']);
  var copy = !!d.copy;
  if (emailsSentToday_() + (copy ? 2 : 1) > DAILY_EMAIL_LIMIT) {
    return { ok: false, error: 'limit' };
  }

  var footer = '\n\n--\nSent through the ' + ORG_NAME + ' "Contact Your MLA" tool on behalf of ' +
               name + ' (' + email + '), postal code ' + postal + '.\n' +
               'Reply to this email to reach ' + name + ' directly.';
  var status = 'Sent';
  try {
    MailApp.sendEmail({
      to: mlaEmail,
      subject: subject,
      body: body + footer,
      replyTo: email,
      name: name + ' via ' + ORG_NAME
    });
    countEmails_(1);
    if (copy) {
      MailApp.sendEmail({
        to: email,
        subject: 'Copy of your letter to ' + mlaName,
        body: 'Thank you for writing to ' + mlaName + '. Here is a copy of your letter.\n\n' +
              'To: ' + mlaEmail + '\nSubject: ' + subject + '\n\n' + body,
        name: ORG_NAME
      });
      countEmails_(1);
    }
  } catch (err) {
    status = 'FAILED: ' + String(err).slice(0, 150);
  }

  sh.appendRow([
    now_(), safe_(name), safe_(email), safe_(postal), safe_(mlaName), safe_(mlaEmail),
    safe_(subject), copy ? 'Yes' : 'No', d.subscribe ? 'Yes' : 'No', status
  ]);
  if (d.subscribe) addSubscriber_(email, name, 'Contact Your MLA');

  return status === 'Sent' ? { ok: true } : { ok: false, error: 'send-failed' };
}

function sendDigest() {
  var props = PropertiesService.getScriptProperties();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var today = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  var files = [], lines = [], marks = {};
  ['Newsletter', 'RSVPs', 'MLA Letters'].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var key = 'digest_' + name;
    var done = parseInt(props.getProperty(key) || '1', 10);
    var last = sh.getLastRow();
    if (last <= done) return;
    var cols = sh.getLastColumn();
    var rows = sh.getRange(1, 1, 1, cols).getValues().concat(sh.getRange(done + 1, 1, last - done, cols).getValues());
    files.push(Utilities.newBlob(csv_(rows), 'text/csv', name.replace(/ /g, '-') + '-' + today + '.csv'));
    lines.push(name + ': ' + (last - done) + ' new');
    marks[key] = String(last);
  });
  if (!files.length) return;
  MailApp.sendEmail({
    to: ARCHIVE_EMAIL,
    subject: 'Website sign-ups ' + today,
    body: lines.join('\n') + '\n\nThe attached files hold the new rows.',
    attachments: files,
    name: ORG_NAME
  });
  for (var k in marks) props.setProperty(k, marks[k]);
}

function setupDailyDigest() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDigest') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDigest').timeBased().everyDays(1).atHour(8).inTimezone(TIMEZONE).create();
}

function csv_(rows) {
  return rows.map(function (r) {
    return r.map(function (v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; }).join(',');
  }).join('\n');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}

function now_() { return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm'); }

function emailOk_(v) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v); }

function line_(v, max) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max); }

function text_(v, max) { return String(v == null ? '' : v).replace(/\r\n/g, '\n').trim().slice(0, max); }

function safe_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function dayKey_() { return 'sent_' + Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd'); }
function emailsSentToday_() { return parseInt(PropertiesService.getScriptProperties().getProperty(dayKey_()) || '0', 10); }
function countEmails_(n) {
  var p = PropertiesService.getScriptProperties();
  p.setProperty(dayKey_(), String(emailsSentToday_() + n));
}
