/**
 * Charger Checkout
 * https://github.com/rhelmstedter/teacher-tools/tree/main/charger-checkout
 *
 * What it does:
 *   1. A Google Form asks "Checking out or returning?"
 *        - Checking out → Name + Period → Submit
 *        - Returning    → Submit (the verified school email identifies the student)
 *   2. On a checkout it alerts you (Google Chat if CHAT_WEBHOOK_URL is set, email if not)
 *      and schedules a reminder for the end of that student's period. If the period
 *      ends without a return, the student gets a reminder and you get one email. A
 *      student who still hasn't returned it gets a second reminder at the last bell.
 *   3. On a return it marks that student's open checkout as Returned, so no reminder
 *      goes out. A return with no matching checkout gets flagged to you.
 *
 * Setup: paste this into script.google.com, fill in the SETTINGS below, set the
 * project time zone (Project Settings), then run setup() ONCE. Running setup() again
 * makes a second form and sheet.
 *
 * Bell times below are for Del Sol High School (OUHSD). At another school, replace
 * the times in SCHEDULES and the days in WEEKDAY_SCHEDULE.
 */

// ===================== SETTINGS =====================

// How students address you. Used in the reminder email.
const TEACHER_NAME = 'Ms. Lastname';

// Where students bring the charger back. Used in the reminder email.
const RETURN_PLACE = 'Room 000';

const PERIODS = [1, 2, 3, 4, 5, 6];

// Optional Google Chat incoming-webhook URL. When set, checkout and return alerts go to
// Chat instead of email. '' = email alerts. Overdue chargers are always emailed.
const CHAT_WEBHOOK_URL = '';

// Also alert you when a charger comes back? (Unmatched returns are always flagged.)
const NOTIFY_ON_RETURN = true;

const ACTION_QUESTION = 'Checking out or returning?';
const CHECK_OUT = 'Checking out';
const RETURNING = 'Returning';

// Bell schedules from delsolhighschool.us/about-us/bell-schedule.
// Each period maps to its END time (24-hour clock). Block days end after tutorial.
const SCHEDULES = {
  regular:  { 1: '9:25',  2: '10:26', 3: '11:52', 4: '12:53', 5: '14:29', 6: '15:30' }, // Mon/Tue
  block:    { 1: '10:32', 2: '10:32', 3: '12:48', 4: '12:48', 5: '15:30', 6: '15:30' }, // Wed/Thu
  lateStart:{ 1: '9:51',  2: '10:48', 3: '12:04', 4: '13:01', 5: '14:33', 6: '15:30' }, // Fri
  rally:    { 1: '9:42',  2: '10:30', 3: '11:37', 4: '12:25', 5: '14:42', 6: '15:30' },
  minimum:  { 1: '9:06',  2: '9:48',  3: '10:40', 4: '11:42', 5: '12:24', 6: '13:06' },
  finals:   { 1: '10:33', 3: '10:33', 5: '10:33', 2: '13:06', 4: '13:06', 6: '13:06' },
};

// Which schedule each weekday uses (0 = Sunday ... 6 = Saturday).
const WEEKDAY_SCHEDULE = { 1: 'regular', 2: 'regular', 3: 'block', 4: 'block', 5: 'lateStart' };

// Days that don't follow the weekly pattern. Add rally and minimum days here.
const SPECIAL_DAYS = {
  '2026-12-16': 'finals',
  '2026-12-17': 'finals',
  '2026-12-18': 'finals',
  // '2027-01-29': 'rally',
  // '2027-02-12': 'minimum',
};

// Log sheet columns (1-based)
const COL = { time: 1, name: 2, period: 3, email: 4, due: 5, reminded: 6, returned: 7, returnedAt: 8, dayEndReminded: 9 };
const HEADERS = ['Checked out', 'Name', 'Period', 'Email', 'Due back', 'Reminder sent', 'Returned', 'Returned at', 'End-of-day reminder'];

// ===================== SETUP (first time only) =====================

function setup() {
  const form = FormApp.create('Borrow a Charger');
  try {
    form.setEmailCollectionType(FormApp.EmailCollectionType.VERIFIED);
  } catch (err) {
    form.setCollectEmail(true); // older API fallback
  }
  try { form.setRequireLogin(true); } catch (err) { /* only works on school accounts */ }
  form.setAllowResponseEdits(false).setLimitOneResponsePerUser(false).setProgressBar(false);

  const action = form.addMultipleChoiceItem().setTitle(ACTION_QUESTION).setRequired(true);
  const page = form.addPageBreakItem().setTitle(CHECK_OUT);
  form.addTextItem().setTitle('Name').setRequired(true);
  form.addMultipleChoiceItem().setTitle('Period').setChoiceValues(PERIODS.map(String)).setRequired(true);
  wireForm_(form, action, page);

  const ss = SpreadsheetApp.create('Charger Checkout Log');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  const log = ss.getSheets()[0].setName('Log');
  formatLog_(log);

  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  props.setProperty('FORM_ID', form.getId());

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onSubmit').forForm(form).onFormSubmit().create();
  ScriptApp.newTrigger('sendDueReminders').timeBased().everyMinutes(5).create();

  Logger.log('Student link: ' + form.getPublishedUrl());
  Logger.log('Edit form:    ' + form.getEditUrl());
  Logger.log('Log sheet:    ' + ss.getUrl());
}

// ===================== FORM HELPERS =====================

function wireForm_(form, action, page) {
  form.setDescription('Borrowing or bringing back a charger? Fill this out each time.')
      .setConfirmationMessage('Got it, thanks!');
  action.setChoices([
    action.createChoice(CHECK_OUT, page),
    action.createChoice(RETURNING, FormApp.PageNavigationType.SUBMIT),
  ]);
}

function formatLog_(log) {
  log.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  log.setFrozenRows(1);
  log.getRange(2, COL.returned, 999, 1).insertCheckboxes();
}

// ===================== ON SUBMIT =====================

function onSubmit(e) {
  const email = e.response.getRespondentEmail();
  const answers = {};
  e.response.getItemResponses().forEach(r => { answers[r.getItem().getTitle()] = String(r.getResponse()); });

  if (answers[ACTION_QUESTION] === RETURNING) {
    handleReturn_(email);
  } else {
    handleCheckout_(email, (answers['Name'] || '').trim(), Number(answers['Period']));
  }
}

function handleCheckout_(email, name, period) {
  const now = new Date();
  const due = dueTime_(now, period);

  withLock_(() => {
    const row = [now, name, period, email, due || 'no class today', '', false, ''];
    logSheet_().appendRow(row);
  });

  const when = due ? fmtTime_(due) : '—';
  notify_(`🔌 Charger out: ${name} (P${period})`,
          `${name} (${email}) borrowed a charger in period ${period}.\nReminder goes out at ${when}.`);
}

function handleReturn_(email) {
  const now = new Date();
  let match = null;

  withLock_(() => {
    const sheet = logSheet_();
    const last = sheet.getLastRow();
    if (last < 2) return;
    const rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      if (String(r[COL.email - 1]).toLowerCase() === email.toLowerCase() && r[COL.returned - 1] !== true) {
        sheet.getRange(i + 2, COL.returned).setValue(true);
        sheet.getRange(i + 2, COL.returnedAt).setValue(now);
        match = { name: r[COL.name - 1], period: r[COL.period - 1] };
        break;
      }
    }
  });

  if (!match) {
    notify_(`⚠️ Charger return with no open checkout: ${email}`,
            `${email} marked a charger returned at ${fmtTime_(now)}, but they have no open checkout.\n` +
            `They may be returning a friend's charger. Tick the right row in the Log sheet.`);
  } else if (NOTIFY_ON_RETURN) {
    notify_(`✅ Charger returned: ${match.name} (P${match.period})`,
            `${match.name} (${email}) returned their charger at ${fmtTime_(now)}.`);
  }
}

// ===================== REMINDERS (every 5 min) =====================

function sendDueReminders() {
  const sheet = logSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const now = new Date();
  const overdue = [];

  rows.forEach((r, i) => {
    const name = r[COL.name - 1], period = r[COL.period - 1], email = r[COL.email - 1];
    const checkedOut = r[COL.time - 1], due = r[COL.due - 1];
    const sent = r[COL.reminded - 1], sentEndOfDay = r[COL.dayEndReminded - 1];
    if (r[COL.returned - 1] === true || !(due instanceof Date)) return;
    const first = String(name).split(' ')[0] || 'there';

    // First reminder: when the student's period ends.
    if (!sent) {
      if (due > now) return;
      MailApp.sendEmail(
        email,
        'Reminder: return the charger',
        `Hi ${first},\n\nPeriod ${period} is over. Please return the charger you borrowed to ${RETURN_PLACE} ` +
        `and fill out the form again with "${RETURNING}".\n\nThanks!\n${TEACHER_NAME}`
      );
      sheet.getRange(i + 2, COL.reminded).setValue(now);
      overdue.push(`${name} (P${period}, ${email})`);
      return;
    }

    // Second reminder: at the last bell, if the first one went out before then.
    if (sentEndOfDay || !(checkedOut instanceof Date)) return;
    const day = d => Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (day(checkedOut) !== day(now)) return; // only on the day of the checkout
    const endOfDay = endOfDay_(checkedOut);
    if (!endOfDay || due >= endOfDay || endOfDay > now) return;
    MailApp.sendEmail(
      email,
      'Second reminder: return the charger',
      `Hi ${first},\n\nThe school day is over and the charger you borrowed in period ${period} still hasn't been returned. ` +
      `Please bring it back to ${RETURN_PLACE} as soon as you can, and fill out the form with "${RETURNING}" when you do.\n\n` +
      `Thanks!\n${TEACHER_NAME}`
    );
    if (!sheet.getRange(1, COL.dayEndReminded).getValue()) {
      sheet.getRange(1, COL.dayEndReminded).setValue(HEADERS[COL.dayEndReminded - 1]).setFontWeight('bold');
    }
    sheet.getRange(i + 2, COL.dayEndReminded).setValue(now);
  });

  // One email to you per check, listing everyone whose period ended without a return.
  if (overdue.length) {
    const who = overdue.length === 1 ? overdue[0] : `${overdue.length} students`;
    MailApp.sendEmail(
      Session.getEffectiveUser().getEmail(),
      `⏰ Charger not returned: ${who}`,
      `These students' periods ended and they haven't returned their charger. ` +
      `They've each been sent a reminder.\n\n` + overdue.join('\n')
    );
  }
}

// ===================== HELPERS =====================

// Checkout and return alerts go to Google Chat when CHAT_WEBHOOK_URL is set,
// and to your email only when it isn't.
function notify_(subject, body) {
  if (CHAT_WEBHOOK_URL) {
    UrlFetchApp.fetch(CHAT_WEBHOOK_URL, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ text: subject }),
      muteHttpExceptions: true,
    });
  } else {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), subject, body);
  }
}

function dueTime_(date, period) {
  const key = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const name = SPECIAL_DAYS[key] || WEEKDAY_SCHEDULE[date.getDay()];
  const end = name && SCHEDULES[name][period];
  if (!end) return null;

  const [h, m] = end.split(':').map(Number);
  const due = new Date(date);
  due.setHours(h, m, 0, 0);
  // Checked out after that period already ended? Remind 5 minutes from now instead.
  return due > date ? due : new Date(date.getTime() + 5 * 60 * 1000);
}

// The last bell on the day of `date` (the latest period end in that day's schedule).
function endOfDay_(date) {
  const key = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const name = SPECIAL_DAYS[key] || WEEKDAY_SCHEDULE[date.getDay()];
  if (!name) return null;
  const ends = Object.values(SCHEDULES[name]).map(t => {
    const [h, m] = t.split(':').map(Number);
    const d = new Date(date);
    d.setHours(h, m, 0, 0);
    return d;
  });
  return new Date(Math.max(...ends));
}

function fmtTime_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'h:mm a');
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); } finally { lock.releaseLock(); }
}

function logSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return SpreadsheetApp.openById(id).getSheetByName('Log');
}
