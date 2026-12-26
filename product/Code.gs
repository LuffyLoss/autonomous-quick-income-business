/**
 * Same Day Reply: enquiry automation for a small business.
 * Install: paste into a new project at script.google.com, edit CONFIG, run setup() once
 * and accept the permissions. It creates the enquiry form, the sheet and the triggers.
 * The owner's only job: when a visit is agreed, set Status to "Booked" and fill "Booked for".
 */
const CONFIG = {
  businessName: 'Your Business',
  ownerEmail: '',            // blank = the Google account that runs setup()
  services: ['Service one', 'Service two', 'Something else'],
  reviewLink: '',            // blank = no review request is sent
  followUpAfterHours: 24,
  dailyRunHour: 9,
};

const HEAD = ['Received', 'Name', 'Email', 'Service', 'Preferred day', 'Message', 'Status',
  'Booked for', 'Replied', 'Followed up', 'Reminded', 'Review asked'];
const COL = Object.fromEntries(HEAD.map((h, i) => [h, i]));

/* ---------- pure logic (covered by test.js) ---------- */

function oneLine(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().slice(0, 80); }

/** Stops a customer's text from being run as a spreadsheet formula. */
function safeCell(s) { s = String(s == null ? '' : s); return /^[=+\-@\t\r]/.test(s) ? "'" + s : s; }

function dayNumber(ymd) { const p = ymd.split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]) / 864e5; }

/** Which message is due for this row? ymd(date) gives the local yyyy-MM-dd. */
function dueAction(row, now, cfg, ymd) {
  const status = String(row[COL['Status']]).trim().toLowerCase();
  if (status === 'new') {
    const replied = row[COL['Replied']];
    if (!replied) return 'reply';
    if (!row[COL['Followed up']] && now - new Date(replied) >= cfg.followUpAfterHours * 36e5) return 'followUp';
    return null;
  }
  if (status !== 'booked') return null;
  const booked = row[COL['Booked for']];
  if (!(booked instanceof Date) || isNaN(booked)) return null;
  const daysAway = dayNumber(ymd(booked)) - dayNumber(ymd(now));
  if (daysAway === 1 && !row[COL['Reminded']]) return 'reminder';
  if (daysAway <= -1 && daysAway >= -3 && !row[COL['Review asked']] && cfg.reviewLink) return 'review';
  return null;
}

function compose(kind, c, cfg) {
  const name = oneLine(c.name) || 'there', service = oneLine(c.service), biz = cfg.businessName;
  const t = {
    reply: ['We got your enquiry',
      `Thanks for asking about ${service}. We have your request${c.day ? ' for ' + oneLine(c.day) : ''} and will confirm a time with you shortly.\n\nIf anything changes, just reply to this email.`],
    followUp: [`Still interested in ${service}?`,
      `You asked us about ${service} and we don't want to leave you waiting. Would you still like to book?\n\nReply with a day that suits you. If you no longer need it, ignore this and we won't chase again.`],
    reminder: ['See you tomorrow',
      `A quick reminder of your ${service} booking tomorrow, ${c.booked || ''}.\n\nNeed to move it? Reply to this email and we'll find another time.`],
    review: ['How did we do?',
      `Thank you for visiting us for ${service}. If you have a minute, an honest review helps other people find us:\n${cfg.reviewLink}`],
  }[kind];
  return { subject: `${t[0]} | ${biz}`, body: `Hi ${name},\n\n${t[1]}\n\n${biz}` };
}

/* ---------- Google side ---------- */

const STAMP = { reply: 'Replied', followUp: 'Followed up', reminder: 'Reminded', review: 'Review asked' };

function owner_() { return CONFIG.ownerEmail || Session.getEffectiveUser().getEmail(); }
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('Run setup() first.');
  return SpreadsheetApp.openById(id).getSheetByName('Enquiries');
}

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_ID')) throw new Error('Already set up. Nothing was changed.');
  const ss = SpreadsheetApp.create(CONFIG.businessName + ' enquiries');
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  const sh = ss.getSheets()[0].setName('Enquiries');
  sh.appendRow(HEAD);
  sh.setFrozenRows(1);
  sh.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['New', 'Booked', 'Closed'], true).build());
  sh.getRange('H2:H').setNumberFormat('yyyy-mm-dd hh:mm');

  const form = FormApp.create(CONFIG.businessName + ': ask or book');
  form.setCollectEmail(false);
  form.addTextItem().setTitle('Name').setRequired(true);
  form.addTextItem().setTitle('Email').setRequired(true)
    .setValidation(FormApp.createTextValidation().requireTextIsEmail().build());
  form.addListItem().setTitle('Service').setChoiceValues(CONFIG.services).setRequired(true);
  form.addTextItem().setTitle('Preferred day');
  form.addParagraphTextItem().setTitle('Message');

  ScriptApp.newTrigger('onEnquiry').forForm(form).onFormSubmit().create();
  ScriptApp.newTrigger('dailyRun').timeBased().everyDays(1).atHour(CONFIG.dailyRunHour).create();
  props.setProperty('SHEET_ID', ss.getId());
  Logger.log('Form to share: ' + form.getPublishedUrl());
  Logger.log('Enquiry sheet: ' + ss.getUrl());
}

function onEnquiry(e) {
  const a = {};
  e.response.getItemResponses().forEach(r => { a[r.getItem().getTitle()] = r.getResponse(); });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_();
    sh.appendRow([new Date(), safeCell(a['Name']), safeCell(a['Email']), safeCell(a['Service']),
      safeCell(a['Preferred day']), safeCell(a['Message']), 'New', '', '', '', '', '']);
    SpreadsheetApp.flush();
    processRow_(sh, sh.getLastRow(), new Date());
  } finally { lock.releaseLock(); }
}

/** Sends at most one due message for a row, then stamps it so it is never sent twice. */
function processRow_(sh, n, now) {
  const row = sh.getRange(n, 1, 1, HEAD.length).getValues()[0];
  const tz = Session.getScriptTimeZone();
  const kind = dueAction(row, now, CONFIG, d => Utilities.formatDate(d, tz, 'yyyy-MM-dd'));
  if (!kind || MailApp.getRemainingDailyQuota() < 2) return null;
  const booked = row[COL['Booked for']];
  const mail = compose(kind, {
    name: row[COL['Name']], service: row[COL['Service']], day: row[COL['Preferred day']],
    booked: booked instanceof Date ? Utilities.formatDate(booked, tz, 'EEEE d MMMM, HH:mm') : '',
  }, CONFIG);
  MailApp.sendEmail({ to: String(row[COL['Email']]), subject: mail.subject, body: mail.body,
    name: CONFIG.businessName, replyTo: owner_() });
  sh.getRange(n, COL[STAMP[kind]] + 1).setValue(now);
  return kind;
}

function dailyRun() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_(), now = new Date(), sent = [], failed = [];
    for (let n = 2; n <= sh.getLastRow(); n++) {
      try { const k = processRow_(sh, n, now); if (k) sent.push(`Row ${n}: ${STAMP[k].toLowerCase()}`); }
      catch (err) { failed.push(`Row ${n}: ${err.message}`); }
    }
    const rows = sh.getDataRange().getValues().slice(1);
    const waiting = rows.filter(r => r[COL['Status']] === 'New').length;
    if (sent.length || failed.length || waiting) {
      MailApp.sendEmail(owner_(), `${waiting} waiting for a time | ${CONFIG.businessName}`,
        [`Enquiries waiting for you to confirm a time: ${waiting}`, `Messages sent today: ${sent.length}`,
          ...sent, failed.length ? '\nCould not send:' : '', ...failed, '',
          SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getUrl()].join('\n'));
    }
  } finally { lock.releaseLock(); }
}
