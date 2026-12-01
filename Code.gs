/**
 * Google Apps Script backend for Dr. Urvi Pitroda's Website
 * Handles:
 * 1) Patient Reviews (GET approved reviews, POST new pending reviews)
 * 2) Appointment Requests (POST saves to "Appointments" tab + emails drurvipitroda@gmail.com)
 * 3) Clean styled tables, dropdowns, and color-coded status pills in Google Sheets
 */

const DOCTOR_EMAIL = 'drurvipitroda@gmail.com';
const TIMEZONE = 'Asia/Kolkata';

const REVIEWS_SHEET = 'Reviews';
const REVIEWS_HEADERS = ['id', 'created_at', 'name', 'role', 'rating', 'comment', 'status'];
const REVIEWS_STATUS_OPTIONS = ['pending', 'approved', 'rejected'];
const REVIEWS_COL_WIDTHS = [130, 165, 160, 175, 85, 380, 130];

const APPT_SHEET = 'Appointments';
const APPT_HEADERS = ['id', 'created_at', 'name', 'phone', 'session_type', 'preferred_time', 'problem', 'status'];
const APPT_STATUS_OPTIONS = ['new', 'confirmed', 'completed', 'cancelled'];
const APPT_COL_WIDTHS = [130, 165, 160, 140, 135, 155, 360, 130];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🏥 Clinic Manager')
    .addItem('✅ Approve Selected Review', 'approveSelectedReview')
    .addItem('❌ Reject Selected Review', 'rejectSelectedReview')
    .addSeparator()
    .addItem('🎨 Format Reviews Sheet', 'formatReviewsSheet')
    .addItem('🎨 Format Appointments Sheet', 'formatAppointmentsSheet')
    .addToUi();
}

function getOrCreateSheet_(sheetName, headers, colWidths, statusOptions, statusStyles) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    applySheetLayout_(sheet, headers, colWidths, statusOptions, statusStyles, false);
  }
  return sheet;
}

function getReviewsSheet_() {
  return getOrCreateSheet_(
    REVIEWS_SHEET,
    REVIEWS_HEADERS,
    REVIEWS_COL_WIDTHS,
    REVIEWS_STATUS_OPTIONS,
    getReviewStatusStyles_()
  );
}

function getAppointmentsSheet_() {
  return getOrCreateSheet_(
    APPT_SHEET,
    APPT_HEADERS,
    APPT_COL_WIDTHS,
    APPT_STATUS_OPTIONS,
    getApptStatusStyles_()
  );
}

function getReviewStatusStyles_() {
  return [
    { value: 'pending', bg: '#FFF3CD', color: '#856404' },
    { value: 'approved', bg: '#D1E7DD', color: '#0F5132' },
    { value: 'rejected', bg: '#F8D7DA', color: '#842029' }
  ];
}

function getApptStatusStyles_() {
  return [
    { value: 'new', bg: '#CFE2FF', color: '#084298' },
    { value: 'confirmed', bg: '#D1E7DD', color: '#0F5132' },
    { value: 'completed', bg: '#E2E3E5', color: '#41464B' },
    { value: 'cancelled', bg: '#F8D7DA', color: '#842029' }
  ];
}

function applySheetLayout_(sheet, headers, colWidths, statusOptions, statusStyles, isReviewSheet) {
  const maxRows = sheet.getMaxRows();
  const lastRow = sheet.getLastRow();
  const statusCol = headers.length;

  colWidths.forEach((w, idx) => sheet.setColumnWidth(idx + 1, w));

  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#1a7f8e')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(10)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);
  sheet.setFrozenRows(1);

  if (maxRows >= 2) {
    const statusRange = sheet.getRange(2, statusCol, maxRows - 1, 1);
    const statusRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(statusOptions, true)
      .setAllowInvalid(false)
      .build();
    statusRange.setDataValidation(statusRule);

    const rules = statusStyles.map((s) =>
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(s.value)
        .setBackground(s.bg)
        .setFontColor(s.color)
        .setBold(true)
        .setRanges([statusRange])
        .build()
    );
    sheet.setConditionalFormatRules(rules);
  }

  if (lastRow >= 2) {
    for (let r = 2; r <= lastRow; r++) {
      const rawDate = sheet.getRange(r, 2).getValue();
      if (typeof rawDate === 'string' && rawDate.includes('T')) {
        const parsed = new Date(rawDate);
        if (!Number.isNaN(parsed.getTime())) {
          sheet.getRange(r, 2).setValue(formatDisplayDate_(parsed));
        }
      }
      styleRow_(sheet, r, headers.length, statusOptions, isReviewSheet);
    }
  }
}

function styleRow_(sheet, rowIdx, totalCols, statusOptions, isReviewSheet) {
  const bg = rowIdx % 2 === 0 ? '#ffffff' : '#f7f9fc';
  sheet.getRange(rowIdx, 1, 1, totalCols)
    .setVerticalAlignment('middle')
    .setFontSize(10)
    .setBorder(true, true, true, true, true, true, '#d8e6ea', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(rowIdx, 1, 1, totalCols - 1).setBackground(bg);
  sheet.getRange(rowIdx, 1).setFontColor('#6c7a89').setFontSize(9);
  sheet.getRange(rowIdx, 2).setHorizontalAlignment('center');
  sheet.getRange(rowIdx, 3).setFontWeight('bold');

  if (isReviewSheet) {
    sheet.getRange(rowIdx, 5)
      .setNumberFormat('0 "★"')
      .setHorizontalAlignment('center')
      .setFontWeight('bold')
      .setFontColor('#c78300');
    sheet.getRange(rowIdx, 6).setWrap(true);
  } else {
    sheet.getRange(rowIdx, 4).setHorizontalAlignment('center');
    sheet.getRange(rowIdx, 5).setHorizontalAlignment('center');
    sheet.getRange(rowIdx, 6).setHorizontalAlignment('center');
    sheet.getRange(rowIdx, 7).setWrap(true);
  }

  sheet.getRange(rowIdx, totalCols).setHorizontalAlignment('center');
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(statusOptions, true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(rowIdx, totalCols).setDataValidation(statusRule);
  sheet.autoResizeRows(rowIdx, 1);
}

function formatDisplayDate_(dateObj) {
  return Utilities.formatDate(dateObj, TIMEZONE, 'dd MMM yyyy, hh:mm a');
}

function formatReviewsSheet() {
  const sheet = getReviewsSheet_();
  applySheetLayout_(sheet, REVIEWS_HEADERS, REVIEWS_COL_WIDTHS, REVIEWS_STATUS_OPTIONS, getReviewStatusStyles_(), true);
}

function formatAppointmentsSheet() {
  const sheet = getAppointmentsSheet_();
  applySheetLayout_(sheet, APPT_HEADERS, APPT_COL_WIDTHS, APPT_STATUS_OPTIONS, getApptStatusStyles_(), false);
}

/**
 * Run this once from the Apps Script editor to grant Email sending permission.
 */
function authorizeEmail() {
  MailApp.sendEmail({
    to: DOCTOR_EMAIL,
    subject: 'Website Appointment Emails Connected',
    body: 'Email notifications from Dr. Urvi Pitroda Physiotherapy website are now active.'
  });
}

function approveSelectedReview() {
  setSelectedReviewStatus_('approved');
}

function rejectSelectedReview() {
  setSelectedReviewStatus_('rejected');
}

function setSelectedReviewStatus_(nextStatus) {
  const sheet = getReviewsSheet_();
  const activeRange = sheet.getActiveRange();
  if (!activeRange || activeRange.getRow() < 2) {
    SpreadsheetApp.getUi().alert('Please click on a review row (row 2 or below) in the Reviews sheet first.');
    return;
  }
  sheet.getRange(activeRange.getRow(), REVIEWS_HEADERS.length).setValue(nextStatus);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function cleanText_(val) {
  if (typeof val !== 'string') return '';
  return val
    .replace(/[\u0000-\u001F\u007F]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function hasUnsafeMarkup_(val) {
  return /<[^>]*>|javascript\s*:|on\w+\s*=/i.test(val);
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * GET -> returns all approved reviews (newest first).
 */
function doGet() {
  try {
    const sheet = getReviewsSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse_({ ok: true, reviews: [] });
    }

    const values = sheet.getRange(2, 1, lastRow - 1, REVIEWS_HEADERS.length).getValues();
    const approved = [];

    for (let i = values.length - 1; i >= 0; i--) {
      const row = values[i];
      const status = String(row[6] || '').trim().toLowerCase();
      if (status !== 'approved') continue;

      const rating = Math.max(1, Math.min(5, Number(row[4]) || 5));
      approved.push({
        id: String(row[0] || ''),
        createdAt: row[1] ? String(row[1]) : '',
        name: String(row[2] || 'Patient'),
        role: String(row[3] || 'Patient Review'),
        rating: rating,
        comment: String(row[5] || '')
      });
    }

    return jsonResponse_({ ok: true, reviews: approved });
  } catch (err) {
    return jsonResponse_({ ok: false, error: 'Unable to load reviews.' });
  }
}

/**
 * POST -> routes between Appointment Requests (action="appointment") and Reviews.
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    let payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    if (payload.website && String(payload.website).trim() !== '') {
      return jsonResponse_({ ok: false, error: 'Submission rejected.' });
    }

    if (payload.action === 'appointment') {
      return handleAppointmentPost_(payload);
    }
    return handleReviewPost_(payload);
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: 'Error: ' + (err && err.message ? err.message : 'Could not process request.')
    });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

function handleAppointmentPost_(payload) {
  const name = cleanText_(payload.name);
  const phone = cleanText_(payload.phone);
  const problem = cleanText_(payload.problem);
  const preferredTime = cleanText_(payload.time) || 'Not specified';
  const sessionType = cleanText_(payload.type) || 'Not specified';

  if (name.length < 2 || name.length > 80) {
    return jsonResponse_({ ok: false, error: 'Please enter your full name (2–80 characters).' });
  }
  if (!/^[+\d\s()-]{7,25}$/.test(phone)) {
    return jsonResponse_({ ok: false, error: 'Please enter a valid phone number.' });
  }
  if (problem.length < 5 || problem.length > 1000) {
    return jsonResponse_({ ok: false, error: 'Please describe your problem (5–1000 characters).' });
  }
  if (hasUnsafeMarkup_(name + ' ' + phone + ' ' + problem + ' ' + preferredTime + ' ' + sessionType)) {
    return jsonResponse_({ ok: false, error: 'HTML tags or scripts are not allowed.' });
  }

  const sheet = getAppointmentsSheet_();
  const id = 'appt_' + Date.now();
  const createdAt = formatDisplayDate_(new Date());

  sheet.appendRow([
    id,
    createdAt,
    name,
    phone,
    sessionType,
    preferredTime,
    problem,
    'new'
  ]);
  try {
    styleRow_(sheet, sheet.getLastRow(), APPT_HEADERS.length, APPT_STATUS_OPTIONS, false);
  } catch (styleErr) {
    console.error('Appt style error:', styleErr);
  }

  // Send automatic email notification to Dr. Urvi
  const subject = `New Appointment Request: ${name} (${sessionType})`;
  const plainBody =
    `New Physiotherapy Appointment Request\n` +
    `-------------------------------------\n` +
    `Reference ID: ${id}\n` +
    `Submitted At: ${createdAt}\n` +
    `Patient Name: ${name}\n` +
    `Phone Number: ${phone}\n` +
    `Session Type: ${sessionType}\n` +
    `Preferred Time: ${preferredTime}\n` +
    `Problem Description:\n${problem}\n`;

  const htmlBody =
    `<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;border:1px solid #d8e6ea;border-radius:12px;overflow:hidden;">` +
    `<div style="background:#1a7f8e;color:#ffffff;padding:18px 24px;">` +
    `<h2 style="margin:0;font-size:18px;">New Appointment Request</h2>` +
    `<p style="margin:4px 0 0;font-size:12px;opacity:0.9;">Dr. Urvi Pitroda Physiotherapy Website</p>` +
    `</div>` +
    `<div style="padding:20px 24px;color:#1a2332;font-size:14px;line-height:1.6;">` +
    `<p><strong>Patient Name:</strong> ${escapeHtml_(name)}</p>` +
    `<p><strong>Phone Number:</strong> <a href="tel:${escapeHtml_(phone)}">${escapeHtml_(phone)}</a></p>` +
    `<p><strong>Session Type:</strong> ${escapeHtml_(sessionType)}</p>` +
    `<p><strong>Preferred Time:</strong> ${escapeHtml_(preferredTime)}</p>` +
    `<p><strong>Condition / Problem:</strong><br>${escapeHtml_(problem)}</p>` +
    `<hr style="border:none;border-top:1px solid #e6eef2;margin:16px 0;">` +
    `<p style="font-size:12px;color:#5a6a7e;margin:0;">Ref: ${escapeHtml_(id)} · ${escapeHtml_(createdAt)} (Saved in Google Sheet "Appointments" tab)</p>` +
    `</div></div>`;

  let emailSent = true;
  try {
    MailApp.sendEmail({
      to: DOCTOR_EMAIL,
      subject: subject,
      body: plainBody,
      htmlBody: htmlBody
    });
  } catch (mailErr) {
    emailSent = false;
    console.error('MailApp error:', mailErr);
  }

  return jsonResponse_({
    ok: true,
    emailSent: emailSent,
    message: 'Appointment request sent! Dr. Urvi will contact you shortly.'
  });
}

function handleReviewPost_(payload) {
  const name = cleanText_(payload.name);
  const role = cleanText_(payload.role);
  const comment = cleanText_(payload.comment);
  const rating = Number(payload.rating);

  if (name.length < 2 || name.length > 80) {
    return jsonResponse_({ ok: false, error: 'Name must be between 2 and 80 characters.' });
  }
  if (role.length > 80) {
    return jsonResponse_({ ok: false, error: 'Treatment/City must be under 80 characters.' });
  }
  if (!Number.isInteger(rating) || rating < 1 || rating > 5) {
    return jsonResponse_({ ok: false, error: 'Rating must be between 1 and 5 stars.' });
  }
  if (comment.length < 10 || comment.length > 800) {
    return jsonResponse_({ ok: false, error: 'Review must be between 10 and 800 characters.' });
  }
  if (hasUnsafeMarkup_(name) || hasUnsafeMarkup_(role) || hasUnsafeMarkup_(comment)) {
    return jsonResponse_({ ok: false, error: 'HTML tags or scripts are not allowed.' });
  }

  const sheet = getReviewsSheet_();
  const id = 'rev_' + Date.now();
  const createdAt = formatDisplayDate_(new Date());

  sheet.appendRow([
    id,
    createdAt,
    name,
    role || 'Patient Review',
    rating,
    comment,
    'pending'
  ]);
  try {
    styleRow_(sheet, sheet.getLastRow(), REVIEWS_HEADERS.length, REVIEWS_STATUS_OPTIONS, true);
  } catch (styleErr) {
    console.error('Review style error:', styleErr);
  }

  return jsonResponse_({
    ok: true,
    message: 'Thank you! Your review has been submitted and will appear once approved.'
  });
}
