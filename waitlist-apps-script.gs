// Fluvio waitlist: Google Apps Script web app.
// Saves every sign-up to the bound Google Sheet and sends a confirmation e-mail.
//
// Sheet header (row 1), exactly in this order:
//   Timestamp | First name | Last name | Email | Language | Mail
//
// Setup: see ANLEITUNG in the chat / README. Run testMail() once from the editor
// to grant the e-mail permission, then deploy as Web app (Execute as: Me, Access: Anyone).

var SENDER_NAME = 'Fluvio';
// Only needed if this script was NOT opened from the sheet via Extensions > Apps Script (standalone project).
// Then paste the sheet ID here: the long part of the sheet URL between /d/ and /edit.
var SHEET_ID = '';
var SITE = 'https://ffluvio.github.io/';
var CONTACT_EMAIL = 'info.ffluvio@gmail.com'; // shown in the mail footer; check that this is the right address
var LINKEDIN_LISA = 'https://www.linkedin.com/in/lisa-schmuki/';
var LINKEDIN_VANESSA = 'https://www.linkedin.com/in/vanessanadine-hoppler/';

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse(e.postData.contents);
    var email = String(d.email || '').trim().toLowerCase();
    var first = clean(d.first);
    var last = clean(d.last);
    var lang = d.lang === 'de' ? 'de' : 'en';
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email) || email.length > 254) return out({ok: false});

    var sheet = getSheet();
    var n = sheet.getLastRow() - 1;
    if (n > 0) {
      var known = sheet.getRange(2, 4, n, 1).getValues().map(function (r) { return String(r[0]).toLowerCase(); });
      if (known.indexOf(email) > -1) return out({ok: true, duplicate: true}); // no second mail to the same address
    }

    sheet.appendRow([new Date(), first, last, email, lang, '']);
    var row = sheet.getLastRow();

    var status = 'not sent';
    try {
      if (MailApp.getRemainingDailyQuota() > 0) {
        sendConfirmation(email, first, lang);
        status = 'sent';
      } else {
        status = 'quota reached';
      }
    } catch (err) {
      status = 'error';
    }
    sheet.getRange(row, 6).setValue(status); // sign-up is saved even if the mail fails
    return out({ok: true});
  } catch (err) {
    console.error('doPost failed: ' + err);
    return out({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function sendConfirmation(email, first, lang) {
  var de = lang === 'de';
  var hello = first ? (de ? 'Hallo ' : 'Hi ') + first : (de ? 'Hallo' : 'Hi');
  var subject = de ? 'Du stehst auf der Fluvio-Warteliste' : 'You are on the Fluvio waitlist';
  var paras = de ? [
    'Danke für dein Interesse an Fluvio! Du stehst jetzt auf unserer Warteliste und gehörst zu den Ersten, die Zugang erhalten.',
    'Fluvio macht aus deinen Kassenzetteln eine klare Übersicht: Was ist zu Hause, was läuft bald ab und was kannst du heute kochen. Wir melden uns, sobald es losgeht.',
    'Du hast dich auf ' + SITE + ' mit dieser E-Mail-Adresse eingetragen. Wir nutzen deine Daten nur, um dich über den Start von Fluvio zu informieren. Wenn du nicht mehr auf der Liste stehen möchtest, antworte einfach auf diese E-Mail.'
  ] : [
    'Thank you for your interest in Fluvio! You are now on our waitlist and will be among the first to get access.',
    'Fluvio turns your grocery receipts into a clear overview: what is at home, what is about to expire and what you can cook tonight. We will get in touch as soon as we start.',
    'You signed up at ' + SITE + ' with this e-mail address. We only use your data to tell you when Fluvio launches. If you no longer want to be on the list, just reply to this e-mail.'
  ];
  var bye = de ? 'Lisa und Vanessa' : 'Lisa and Vanessa';
  var title = de ? 'Willkommen bei Fluvio' : 'Welcome to Fluvio';
  var questions = de ? 'Fragen oder Anregungen? Schreib uns jederzeit:' : 'Questions or ideas? Write to us any time:';

  var text = title + '\n\n' + hello + ',\n\n' + paras.join('\n\n') + '\n\n' + bye + '\nFluvio\n\n' +
    questions + ' ' + CONTACT_EMAIL + '\nLinkedIn: Lisa ' + LINKEDIN_LISA + ' | Vanessa ' + LINKEDIN_VANESSA;
  var link = 'color:#F57B48;text-decoration:none;font-weight:bold';
  var html = '<div style="font-family:Arial,Helvetica,sans-serif;background:#FFF7EE;padding:24px;color:#614B44">' +
    '<div style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:16px;padding:28px">' +
    '<a href="' + SITE + '"><img src="' + SITE + 'images/fluvio-logo.png" alt="Fluvio" width="140" style="display:block;border:0;margin-bottom:20px"></a>' +
    '<h1 style="font-size:22px;line-height:1.3;margin:0 0 16px;color:#463526">' + esc(title) + '</h1>' +
    '<p style="font-size:16px;line-height:1.5"><b>' + esc(hello) + ',</b></p>' +
    paras.map(function (p) { return '<p style="font-size:15px;line-height:1.6">' + esc(p) + '</p>'; }).join('') +
    '<p style="font-size:15px;line-height:1.6">' + esc(bye) + '<br>Fluvio</p>' +
    '<hr style="border:0;border-top:1px solid #FFDFCB;margin:24px 0 16px">' +
    '<p style="font-size:13px;line-height:1.6;margin:0">' + esc(questions) + ' <a href="mailto:' + CONTACT_EMAIL + '" style="' + link + '">' + CONTACT_EMAIL + '</a><br>' +
    'LinkedIn: <a href="' + LINKEDIN_LISA + '" style="' + link + '">Lisa Schmuki</a> · <a href="' + LINKEDIN_VANESSA + '" style="' + link + '">Vanessa N. Hoppler</a></p>' +
    '</div></div>';

  MailApp.sendEmail({to: email, subject: subject, body: text, htmlBody: html, name: SENDER_NAME});
}

function getSheet() {
  var ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('No sheet found: open the script from the sheet (Extensions > Apps Script) or set SHEET_ID.');
  return ss.getSheets()[0];
}

// Run this from the editor to simulate a sign-up: it must add a row and send a mail. Result appears under View > Logs.
function testPost() {
  var r = doPost({postData: {contents: JSON.stringify({first: 'Test', last: 'Person', email: Session.getActiveUser().getEmail(), lang: 'de'})}});
  console.log(r.getContent());
}

// Run this once from the editor: grants the e-mail permission and sends a test mail to yourself.
function testMail() {
  sendConfirmation(Session.getActiveUser().getEmail(), 'Test', 'de');
}

function clean(v) {
  var s = String(v || '').replace(/[\u0000-\u001f<>]/g, '').trim().slice(0, 80);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // keeps sheet formulas out of the table
}
function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
