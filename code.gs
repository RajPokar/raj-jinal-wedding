/**
 * =========================================================================
 * Wedding Guest List Script (Multilingual v2.3 — Single-Page Routing + API)
 * Sheet / Tab Name: "Guests"
 *
 * Existing columns kept intact (matching index.html CSV parser):
 *   Col A (1):  ID
 *   Col B (2):  Guest Name (Gujarati)
 *   Col C (3):  Members ("સહપરિવાર" / "બંને")
 *   Col D (4):  WhatsApp No
 *   Col E (5):  Invite Link (GU -> ?id=, HI -> ?id=...&lang=hi, EN -> ?id=...&lang=en)
 *   Col F (6):  Send on WhatsApp (individual HYPERLINK — multilingual ready!)
 *   Col G (7):  Status ("Pending" / "Sent")
 *   Col H (8):  English Name
 *   Col I (9):  Event Group ("All" / "Morning")
 *   Col J (10): Sent At (IST timestamp logged when marked Sent)
 *   Col K (11): Select (checkbox for picking multiple guests to send together)
 *
 * Multilingual columns added safely by setupDropdownsAndBackfill():
 *   Col L (12): Language ("Gujarati" / "Hindi" / "English") — default Gujarati
 *   Col M (13): Hindi Name (optional Devanagari name for Hindi invites)
 *
 * Single-page invite routing (v2.3 — no hi.html / en.html required):
 *   - Gujarati -> https://rajpokar.github.io/raj-jinal-wedding/?id=101
 *   - Hindi    -> https://rajpokar.github.io/raj-jinal-wedding/?id=103&lang=hi
 *   - English  -> https://rajpokar.github.io/raj-jinal-wedding/?id=104&lang=en
 *
 * WhatsApp message wording (v2.1+):
 *   - Both "All" and "Morning" events always receive the wedding wording
 *     ("શુભ લગ્ન પ્રસંગે" / "शुभ विवाह प्रसंग" / "auspicious wedding").
 *   - Final concise invitation CTA lines across all three languages.
 *
 * Web App Deploy Settings (for same-repo admin.html):
 *   Deploy -> Manage deployments -> Edit -> Version: New version -> Deploy
 *   (Or New deployment -> Web app: Execute as Me, Who has access Anyone)
 * =========================================================================
 */

// Configuration constants matching the "Guests" tab layout
const SHEET_NAME = 'Guests';
const HEADER_ROW = 1;
const DEFAULT_DROPDOWN_END_ROW = 500;
const BASE_INVITE_URL = 'https://rajpokar.github.io/raj-jinal-wedding/';

// Kept for API schema compatibility; both "All" and "Morning" always use wedding wording.
const USE_MORNING_WORDING = false;

// 1-based column indices in Google Sheets
const COLS = {
  id: 1,
  guestName: 2,
  members: 3,
  phone: 4,
  inviteLink: 5,
  sendLink: 6,
  status: 7,
  englishName: 8,
  eventGroup: 9,
  sentAt: 10,
  select: 11,
  language: 12,
  hindiName: 13,
};

// First (default) option for each dropdown column
const DEFAULTS = {
  members: 'સહપરિવાર',
  status: 'Pending',
  eventGroup: 'All',
  language: 'Gujarati',
};

// Allowed dropdown choices for each column
const DROPDOWN_OPTIONS = {
  members: ['સહપરિવાર', 'બંને'],
  status: ['Pending', 'Sent'],
  eventGroup: ['All', 'Morning'],
  language: ['Gujarati', 'Hindi', 'English'],
};

// ScriptProperties keys (shared securely across Sidebar + Web App API)
const TEST_PHONE_PROP_KEY = 'WEDDING_TEST_PHONE';
const ADMIN_PIN_SALT_KEY = 'WEDDING_ADMIN_PIN_SALT';
const ADMIN_PIN_HASH_KEY = 'WEDDING_ADMIN_PIN_HASH';

/**
 * Simple trigger — adds the "Wedding Invites" menu every time you open the sheet.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Wedding Invites')
    .addItem('Send Queue (Checked / Pending)', 'openSendQueueSidebar')
    .addItem('Send Selected Row', 'openSelectedRowSidebar')
    .addSeparator()
    .addItem('Set / Change Admin PIN (Web Dashboard)', 'promptSetAdminPin')
    .addItem('Update Formulas (Multilingual E & F)', 'promptUpdateMultilingualFormulas')
    .addItem('Clear All Checkboxes (Col K)', 'clearAllCheckboxes')
    .addItem('Setup Dropdowns & Columns', 'setupDropdownsAndBackfill')
    .addToUi();
}

/**
 * Simple trigger — runs automatically on any edit or paste into ID or any Name column
 * (Col A, B, H, or M). Fills blank defaults WITHOUT overwriting existing selections.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e - Edit event object.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) {
      console.warn(
        'onEdit runs automatically when you edit the "Guests" sheet. ' +
        'To configure dropdowns and columns once, run setupDropdownsAndBackfill.'
      );
      return;
    }

    const sheet = e.range.getSheet();
    if (sheet.getName().trim() !== SHEET_NAME) return;

    const startCol = e.range.getColumn();
    const endCol = startCol + e.range.getNumColumns() - 1;
    const touchesIdentityCol =
      (startCol <= COLS.guestName && endCol >= COLS.id) ||
      (startCol <= COLS.englishName && endCol >= COLS.englishName) ||
      (startCol <= COLS.hindiName && endCol >= COLS.hindiName);
    if (!touchesIdentityCol) return;

    const startRow = Math.max(e.range.getRow(), HEADER_ROW + 1);
    const endRow = e.range.getRow() + e.range.getNumRows() - 1;
    if (startRow > endRow) return;

    ensureMinColumns_(sheet, COLS.hindiName);
    const numRows = endRow - startRow + 1;
    fillBlankDefaultsForRows(sheet, startRow, numRows, false);
  } catch (err) {
    console.error('Error in onEdit auto-default script:', err);
  }
}

/**
 * Prompts the spreadsheet owner to set or rotate the Family PIN for admin.html.
 * Stores only a random salt + SHA-256 hash inside ScriptProperties.
 */
function promptSetAdminPin() {
  const ui = SpreadsheetApp.getUi();
  const hasPin = Boolean(
    PropertiesService.getScriptProperties().getProperty(ADMIN_PIN_HASH_KEY)
  );
  const res = ui.prompt(
    hasPin ? 'Change Web Dashboard PIN' : 'Set Web Dashboard PIN',
    'Enter a Family PIN / passcode (4 to 32 characters; 6+ recommended).\n' +
    'This PIN protects your admin.html dashboard on Google\'s server — never stored in GitHub.',
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const pin = String(res.getResponseText() || '').trim();
  if (pin.length < 4 || pin.length > 32) {
    ui.alert('PIN Not Saved', 'Please choose a PIN between 4 and 32 characters.', ui.ButtonSet.OK);
    return;
  }

  saveAdminPinHash_(pin);
  ui.alert(
    'Admin PIN Saved!',
    'Your Family PIN is securely hashed and active.\n' +
    'If you just updated Code.gs, remember to deploy a new Web App version so admin.html uses the latest script.',
    ui.ButtonSet.OK
  );
}

/**
 * Upgrades Column E (Invite Link) and Column F (Send on WhatsApp) across rows 2..targetEndRow
 * to use single-page index.html links (?id=, ?id=...&lang=hi, ?id=...&lang=en).
 */
function promptUpdateMultilingualFormulas() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    'Update Multilingual Formulas (Columns E & F)',
    'Replace formulas in E2:E500 (Invite Link) and F2:F500 (Send on WhatsApp) with multilingual formulas that read Col L (Language), Col M (Hindi Name), and route links to ?id=, ?id=&lang=hi, and ?id=&lang=en?\n\n' +
    'Existing guest names, phone numbers, statuses, and checkboxes will NOT be touched.',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) return;

  const count = updateMultilingualFormulasInternal_();
  ui.alert(
    'Formulas Updated!',
    'Multilingual Invite Link (Col E) and WhatsApp (Col F) formulas have been applied through row ' + count + '.\n' +
    'Gujarati uses ?id=, Hindi uses ?id=...&lang=hi, and English uses ?id=...&lang=en!',
    ui.ButtonSet.OK
  );
}

/**
 * Opens the safe Send Queue sidebar pre-set to batch mode (Checked / Pending / Group / Language).
 */
function openSendQueueSidebar() {
  const html = HtmlService.createHtmlOutput(getSendQueueHtml_('batch'))
    .setTitle('Wedding WhatsApp Queue')
    .setWidth(370);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Opens the same sidebar pre-selected to the currently highlighted row (individual send).
 */
function openSelectedRowSidebar() {
  const html = HtmlService.createHtmlOutput(getSendQueueHtml_('single'))
    .setTitle('Wedding WhatsApp Queue')
    .setWidth(370);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Safely clears all checked checkboxes in Column K after confirmation.
 */
function clearAllCheckboxes() {
  const ui = SpreadsheetApp.getUi();
  const sheet = getGuestsSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow <= HEADER_ROW) {
    ui.alert('No guest rows found to clear.');
    return;
  }

  const answer = ui.alert(
    'Clear All Checkboxes',
    'Uncheck every row in Column K ("Select")?',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) return;

  sheet.getRange(HEADER_ROW + 1, COLS.select, lastRow - HEADER_ROW, 1).setValue(false);
  SpreadsheetApp.flush();
  SpreadsheetApp.getActiveSpreadsheet().toast('All checkboxes cleared.', 'Wedding Invites', 3);
}

/**
 * One-time manual setup function (safe to re-run anytime):
 *  - Ensures sheet has at least 13 columns (A through M)
 *  - Adds missing headers: Event Group (I1), Sent At (J1), Select (K1), Language (L1), Hindi Name (M1)
 *  - Normalizes legacy "આપ બંને" values in Column C to "બંને"
 *  - Backfills blank defaults for existing rows (C, G, I, L)
 *  - Applies dropdowns on C2:C500, G2:G500, I2:I500, L2:L500
 *  - Applies timestamp formatting on J2:J500 and checkboxes on K2:K500 (preserves ticked rows)
 */
function setupDropdownsAndBackfill() {
  try {
    const sheet = getGuestsSheet_();
    ensureMinColumns_(sheet, COLS.hindiName);

    // 1. Add missing headers safely without overwriting existing titles
    setHeaderIfBlank_(sheet, COLS.eventGroup, 'Event Group');
    setHeaderIfBlank_(sheet, COLS.sentAt, 'Sent At');
    setHeaderIfBlank_(sheet, COLS.select, 'Select');
    setHeaderIfBlank_(sheet, COLS.language, 'Language');
    setHeaderIfBlank_(sheet, COLS.hindiName, 'Hindi Name');

    // 2. Determine row span safely (covers up to row 500 or last filled row)
    const lastRow = sheet.getLastRow();
    const maxRows = sheet.getMaxRows();
    const targetEndRow = Math.max(
      lastRow,
      Math.min(maxRows, DEFAULT_DROPDOWN_END_ROW)
    );

    // 3. Backfill defaults and normalize legacy "આપ બંને" -> "બંને"
    let summary = {
      membersUpdated: 0,
      statusUpdated: 0,
      groupUpdated: 0,
      languageUpdated: 0,
      membersNormalized: 0,
    };

    if (lastRow > HEADER_ROW) {
      summary = fillBlankDefaultsForRows(
        sheet,
        HEADER_ROW + 1,
        lastRow - HEADER_ROW,
        true
      );
    }

    // 4. Apply dropdowns, timestamp format, and non-destructive checkboxes
    if (targetEndRow > HEADER_ROW) {
      const rowCount = targetEndRow - HEADER_ROW;

      sheet
        .getRange(HEADER_ROW + 1, COLS.members, rowCount, 1)
        .setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.members));
      sheet
        .getRange(HEADER_ROW + 1, COLS.status, rowCount, 1)
        .setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.status));
      sheet
        .getRange(HEADER_ROW + 1, COLS.eventGroup, rowCount, 1)
        .setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.eventGroup));
      sheet
        .getRange(HEADER_ROW + 1, COLS.language, rowCount, 1)
        .setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.language));

      sheet
        .getRange(HEADER_ROW + 1, COLS.sentAt, rowCount, 1)
        .setNumberFormat('dd-mmm-yyyy hh:mm am/pm');

      const checkboxRule = SpreadsheetApp.newDataValidation()
        .requireCheckbox()
        .build();
      sheet
        .getRange(HEADER_ROW + 1, COLS.select, rowCount, 1)
        .setDataValidation(checkboxRule);
    }

    SpreadsheetApp.flush();
    Logger.log(
      'Setup complete on "' + SHEET_NAME + '"! ' +
      'Rules applied through row ' + targetEndRow + '. ' +
      'Members defaulted: ' + summary.membersUpdated + ', ' +
      'Members normalized: ' + summary.membersNormalized + ', ' +
      'Status defaulted: ' + summary.statusUpdated + ', ' +
      'Event Group defaulted: ' + summary.groupUpdated + ', ' +
      'Language defaulted: ' + summary.languageUpdated + '. ' +
      'Columns L (Language) and M (Hindi Name) are ready.'
    );
  } catch (err) {
    console.error('Error in setupDropdownsAndBackfill:', err);
    throw err;
  }
}

/* =========================================================================
 * WEB APP API (Powers same-repo admin.html — Zero guest data returned without PIN)
 * ========================================================================= */

/**
 * Harmless GET health check (exposes zero guest data).
 */
function doGet() {
  const hasPin = Boolean(
    PropertiesService.getScriptProperties().getProperty(ADMIN_PIN_HASH_KEY)
  );
  return jsonOut_({
    ok: true,
    version: '2.3-multilingual',
    service: 'Raj & Jinal Wedding Guest API',
    pinConfigured: hasPin,
    useMorningWording: false,
  });
}

/**
 * Main POST API handler for admin.html.
 * Expects Content-Type: text/plain;charset=utf-8 with JSON body (avoids CORS preflight).
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOut_({ ok: false, error: 'Empty request body.' });
    }

    let body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return jsonOut_({ ok: false, error: 'Invalid JSON payload.' });
    }

    // 1. Server-side PIN verification before touching any sheet data
    const auth = verifyPin_(body.pin);
    if (!auth.ok) {
      if (auth.code === 'BAD_PIN') {
        Utilities.sleep(450); // Slows brute-force guessing
      }
      return jsonOut_(auth);
    }

    const action = String(body.action || 'getGuests').trim();

    // Read-only actions
    if (action === 'ping' || action === 'getGuests') {
      return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
    }

    // Mutating actions use ScriptLock so phone (admin.html) + laptop (Sidebar) never collide
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
      return jsonOut_({
        ok: false,
        code: 'BUSY',
        error: 'Sheet is updating from another device. Please try again in a second.',
      });
    }

    try {
      if (action === 'saveTestPhone') {
        const res = saveTestPhone(body.phone);
        if (!res.ok) return jsonOut_(res);
        return jsonOut_({ ok: true, testPhone: res.phone });
      }

      if (action === 'markSent') {
        const row = resolveGuestRow_(body.row, body.expectedId);
        const res = markGuestSentInternal_(row, body.uncheckAfter !== false);
        return jsonOut_(Object.assign({ ok: true, result: res }, buildInviteSnapshot_(false)));
      }

      if (action === 'markPending') {
        const row = resolveGuestRow_(body.row, body.expectedId);
        const sheet = getGuestsSheet_();
        sheet.getRange(row, COLS.status).setValue('Pending');
        sheet.getRange(row, COLS.sentAt).clearContent();
        SpreadsheetApp.flush();
        return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
      }

      if (action === 'toggleSelect') {
        const row = resolveGuestRow_(body.row, body.expectedId);
        const sheet = getGuestsSheet_();
        const checked = Boolean(body.selected);
        sheet.getRange(row, COLS.select).setValue(checked);
        SpreadsheetApp.flush();
        return jsonOut_({
          ok: true,
          row: row,
          id: String(sheet.getRange(row, COLS.id).getValue() || '').trim(),
          selected: checked,
        });
      }

      if (action === 'bulkSelect') {
        const sheet = getGuestsSheet_();
        if (body.clearAll) {
          const lastRow = sheet.getLastRow();
          if (lastRow > HEADER_ROW) {
            sheet.getRange(HEADER_ROW + 1, COLS.select, lastRow - HEADER_ROW, 1).setValue(false);
          }
        } else if (Array.isArray(body.targets)) {
          const selected = Boolean(body.selected);
          const idToRow = buildIdToRowMap_(sheet);
          body.targets.forEach(function (t) {
            const targetId = String((t && t.id) || '').trim();
            const r = targetId && idToRow[targetId] ? idToRow[targetId] : Number(t && t.row);
            if (r >= HEADER_ROW + 1) {
              sheet.getRange(r, COLS.select).setValue(selected);
            }
          });
        }
        SpreadsheetApp.flush();
        return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
      }

      if (action === 'addGuest') {
        const added = addGuestInternal_(body.guest || {});
        if (!added.ok) return jsonOut_(added);
        return jsonOut_(Object.assign({ ok: true, guest: added.guest }, buildInviteSnapshot_(false)));
      }

      if (action === 'updateGuest') {
        const updated = updateGuestInternal_(body.row, body.expectedId, body.guest || {});
        if (!updated.ok) return jsonOut_(updated);
        return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
      }

      if (action === 'deleteGuest') {
        const row = resolveGuestRow_(body.row, body.expectedId);
        const sheet = getGuestsSheet_();
        sheet.deleteRow(row);
        SpreadsheetApp.flush();
        return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
      }

      if (action === 'runSetup') {
        setupDropdownsAndBackfill();
        return jsonOut_(Object.assign({ ok: true }, buildInviteSnapshot_(false)));
      }

      if (action === 'updateFormulas') {
        const endRow = updateMultilingualFormulasInternal_();
        return jsonOut_(Object.assign({ ok: true, updatedThroughRow: endRow }, buildInviteSnapshot_(false)));
      }

      return jsonOut_({ ok: false, error: 'Unknown API action: ' + action });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error('Error in doPost:', err);
    return jsonOut_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

/* =========================================================================
 * SHARED GUEST DATA & SHEET MUTATION HELPERS (Sidebar + Web App API)
 * ========================================================================= */

/**
 * Returns live guest rows, counts, active row, and saved test phone to the sidebar.
 */
function getInviteSnapshot() {
  return buildInviteSnapshot_(true);
}

/**
 * Normalizes any raw Language cell value to canonical "Gujarati" | "Hindi" | "English".
 */
function normalizeLanguageLabel_(raw) {
  const s = String(raw || '').trim().toLowerCase();
  if (s === 'hi' || s.indexOf('hin') === 0 || s === 'हिंदी' || s === 'हिन्दी') return 'Hindi';
  if (s === 'en' || s.indexOf('eng') === 0) return 'English';
  return 'Gujarati';
}

function languageLabelToCode_(label) {
  const norm = normalizeLanguageLabel_(label);
  if (norm === 'Hindi') return 'hi';
  if (norm === 'English') return 'en';
  return 'gu';
}

/**
 * Picks the cleanest guest display name for a given language with safe fallbacks.
 */
function pickLocalizedName_(nameGu, nameHi, nameEn, langCode) {
  if (langCode === 'hi') return nameHi || nameEn || nameGu || 'अतिथि';
  if (langCode === 'en') return nameEn || nameGu || nameHi || 'Guest';
  return nameGu || nameEn || nameHi || 'મહેમાન';
}

/**
 * Builds the single-page guest invite URL:
 *   Gujarati -> https://rajpokar.github.io/raj-jinal-wedding/?id=101
 *   Hindi    -> https://rajpokar.github.io/raj-jinal-wedding/?id=103&lang=hi
 *   English  -> https://rajpokar.github.io/raj-jinal-wedding/?id=104&lang=en
 */
function buildInviteLink_(id, langCode) {
  const cleanId = String(id || '').trim();
  const hasLangParam = langCode === 'hi' || langCode === 'en';
  if (!cleanId) {
    return hasLangParam ? BASE_INVITE_URL + '?lang=' + langCode : BASE_INVITE_URL;
  }
  return BASE_INVITE_URL + '?id=' + encodeURIComponent(cleanId) + (hasLangParam ? '&lang=' + langCode : '');
}

/**
 * Core snapshot builder shared by Google Sheets Sidebar and admin.html API.
 */
function buildInviteSnapshot_(includeActiveRow) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getGuestsSheet_();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  const lastRow = sheet.getLastRow();

  let activeRow = null;
  if (includeActiveRow) {
    const activeRange = sheet.getActiveRange();
    const activeSheetName = ss.getActiveSheet().getName().trim();
    activeRow =
      activeSheetName === SHEET_NAME && activeRange && activeRange.getRow() >= HEADER_ROW + 1
        ? activeRange.getRow()
        : null;
  }

  const savedTestPhone = getSavedTestPhone_();

  const guests = [];
  const counts = {
    total: 0,
    pending: 0,
    sent: 0,
    checked: 0,
    checkedPending: 0,
    pendingAll: 0,
    pendingMorning: 0,
    groupAll: 0,
    groupMorning: 0,
    langGu: 0,
    langHi: 0,
    langEn: 0,
    invalidPhone: 0,
  };

  let maxNumericId = 100;

  if (lastRow > HEADER_ROW) {
    const numRows = lastRow - HEADER_ROW;
    const colsToRead = Math.min(sheet.getMaxColumns(), COLS.hindiName);
    const values = sheet.getRange(HEADER_ROW + 1, 1, numRows, colsToRead).getValues();

    for (let i = 0; i < values.length; i++) {
      const rowValues = values[i];
      const rowNum = HEADER_ROW + 1 + i;

      const id = String(rowValues[COLS.id - 1] || '').trim();
      const name = String(rowValues[COLS.guestName - 1] || '').trim();
      const englishName = String(rowValues[COLS.englishName - 1] || '').trim();
      const hindiName = colsToRead >= COLS.hindiName ? String(rowValues[COLS.hindiName - 1] || '').trim() : '';

      if (!id && !name && !englishName && !hindiName) continue;

      if (/^\d+$/.test(id)) {
        const parsedId = parseInt(id, 10);
        if (parsedId > maxNumericId) maxNumericId = parsedId;
      }

      const rawMembers = String(rowValues[COLS.members - 1] || '').trim() || DEFAULTS.members;
      const members = rawMembers.replace(/^આપ\s+બંને$/, 'બંને');
      const rawPhone = String(rowValues[COLS.phone - 1] || '').trim();
      const phone = normalizeIndianPhone_(rawPhone);
      const phoneValid = phone.length >= 10 && phone.length <= 15;

      const rawStatus = String(rowValues[COLS.status - 1] || '').trim();
      const status = /^sent$/i.test(rawStatus) ? 'Sent' : 'Pending';
      const rawGroup = String(rowValues[COLS.eventGroup - 1] || '').trim();
      const group = /morning/i.test(rawGroup) ? 'Morning' : 'All';

      const rawLang = colsToRead >= COLS.language ? rowValues[COLS.language - 1] : '';
      const language = normalizeLanguageLabel_(rawLang);
      const langCode = languageLabelToCode_(language);

      const inviteLink = buildInviteLink_(id, langCode);

      const sentAtRaw = colsToRead >= COLS.sentAt ? rowValues[COLS.sentAt - 1] : '';
      let sentAt = '';
      if (sentAtRaw instanceof Date && !isNaN(sentAtRaw.getTime())) {
        sentAt = Utilities.formatDate(sentAtRaw, tz, 'dd-MMM-yyyy hh:mm a');
      } else if (sentAtRaw) {
        sentAt = String(sentAtRaw).trim();
      }

      const selectRaw = colsToRead >= COLS.select ? rowValues[COLS.select - 1] : false;
      const selected = selectRaw === true || String(selectRaw).trim().toUpperCase() === 'TRUE';

      const localizedName = pickLocalizedName_(name, hindiName, englishName, langCode);
      const parts = buildMessageParts_(localizedName, inviteLink, group, langCode);
      const apiUrl = phoneValid ? buildWhatsAppUrl_(phone, parts, false) : '';
      const webUrl = phoneValid ? buildWhatsAppUrl_(phone, parts, true) : '';

      counts.total++;
      if (group === 'Morning') counts.groupMorning++;
      else counts.groupAll++;

      if (langCode === 'hi') counts.langHi++;
      else if (langCode === 'en') counts.langEn++;
      else counts.langGu++;

      if (status === 'Sent') {
        counts.sent++;
      } else {
        counts.pending++;
        if (group === 'Morning') counts.pendingMorning++;
        else counts.pendingAll++;
      }
      if (selected) {
        counts.checked++;
        if (status === 'Pending') counts.checkedPending++;
      }
      if (!phoneValid) counts.invalidPhone++;

      guests.push({
        row: rowNum,
        id: id,
        name: name,
        englishName: englishName,
        hindiName: hindiName,
        language: language,
        langCode: langCode,
        members: members,
        rawPhone: rawPhone,
        phone: phone,
        phoneValid: phoneValid,
        inviteLink: inviteLink,
        status: status,
        group: group,
        sentAt: sentAt,
        selected: selected,
        messageText: parts.displayText,
        apiUrl: apiUrl,
        webUrl: webUrl,
      });
    }
  }

  return {
    guests: guests,
    counts: counts,
    activeRow: activeRow,
    nextSuggestedId: String(maxNumericId + 1),
    testPhone: savedTestPhone,
    useMorningWording: false,
    serverTime: Utilities.formatDate(new Date(), tz, 'dd-MMM-yyyy hh:mm a'),
  };
}

/**
 * Saves the sender's own test WhatsApp number inside ScriptProperties (shared by Sidebar + admin.html).
 */
function saveTestPhone(rawPhone) {
  const normalized = normalizeIndianPhone_(rawPhone);
  if (normalized.length < 10 || normalized.length > 15) {
    return { ok: false, error: 'Enter a valid WhatsApp number with country code (e.g. 919673337175).' };
  }
  PropertiesService.getScriptProperties().setProperty(TEST_PHONE_PROP_KEY, normalized);
  return { ok: true, phone: normalized };
}

/**
 * Marks a single guest row as "Sent", logs IST timestamp in Col J, and unchecks Col K.
 */
function markGuestSent(rowNumber, uncheckAfter) {
  return markGuestSentInternal_(rowNumber, uncheckAfter);
}

function markGuestSentInternal_(rowNumber, uncheckAfter) {
  const sheet = getGuestsSheet_();
  const row = Number(rowNumber);
  const lastRow = sheet.getLastRow();

  if (!row || row < HEADER_ROW + 1 || row > lastRow) {
    throw new Error('Invalid guest row number: ' + rowNumber);
  }

  const colsToRead = Math.min(sheet.getMaxColumns(), COLS.hindiName);
  const vals = sheet.getRange(row, 1, 1, colsToRead).getValues()[0];
  const hasAny =
    String(vals[COLS.id - 1] || '').trim() !== '' ||
    String(vals[COLS.guestName - 1] || '').trim() !== '' ||
    String(vals[COLS.englishName - 1] || '').trim() !== '' ||
    (colsToRead >= COLS.hindiName && String(vals[COLS.hindiName - 1] || '').trim() !== '');

  if (!hasAny) {
    throw new Error('Row ' + row + ' no longer contains a guest ID or name.');
  }

  const now = new Date();
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Kolkata';
  const formatted = Utilities.formatDate(now, tz, 'dd-MMM-yyyy hh:mm a');

  sheet.getRange(row, COLS.status).setValue('Sent');
  sheet.getRange(row, COLS.sentAt).setValue(now).setNumberFormat('dd-mmm-yyyy hh:mm am/pm');
  if (uncheckAfter !== false) {
    sheet.getRange(row, COLS.select).setValue(false);
  }

  SpreadsheetApp.flush();
  return { ok: true, row: row, id: String(vals[COLS.id - 1] || '').trim(), sentAt: formatted };
}

/**
 * Adds a new guest safely at the first row after the last occupied row.
 */
function addGuestInternal_(guest) {
  const sheet = getGuestsSheet_();
  ensureMinColumns_(sheet, COLS.hindiName);

  const name = String(guest.name || '').trim();
  const englishName = String(guest.englishName || '').trim();
  const hindiName = String(guest.hindiName || '').trim();
  const language = normalizeLanguageLabel_(guest.language || DEFAULTS.language);

  if (!name && !englishName && !hindiName) {
    return { ok: false, error: 'Please enter at least one guest name (Gujarati, Hindi, or English).' };
  }
  if (language === 'Gujarati' && !name) {
    return { ok: false, error: 'Gujarati Guest Name is required for Gujarati invitations.' };
  }
  if (language === 'Hindi' && !hindiName && !englishName) {
    return { ok: false, error: 'Hindi Name (or English Name fallback) is required for Hindi invitations.' };
  }
  if (language === 'English' && !englishName && !name) {
    return { ok: false, error: 'English Name is required for English invitations.' };
  }

  const idMap = buildIdToRowMap_(sheet);
  let id = String(guest.id || '').trim();
  if (!id) {
    id = getNextGuestId_(sheet);
  }
  if (idMap[id]) {
    return { ok: false, error: 'Guest ID "' + id + '" already exists on row ' + idMap[id] + '.' };
  }

  const targetRow = findLastGuestRow_(sheet) + 1;
  if (targetRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), 25);
  }

  const membersRaw = String(guest.members || '').trim() || DEFAULTS.members;
  const members = membersRaw.replace(/^આપ\s+બંને$/, 'બંને') === 'બંને' ? 'બંને' : 'સહપરિવાર';
  const phone = normalizeIndianPhone_(guest.phone || '');
  const group = /morning/i.test(String(guest.group || '')) ? 'Morning' : 'All';
  const status = /^sent$/i.test(String(guest.status || '')) ? 'Sent' : 'Pending';

  // Ensure phone & ID stay plain text (no scientific notation)
  sheet.getRange(targetRow, COLS.id).setNumberFormat('@').setValue(id);
  sheet.getRange(targetRow, COLS.guestName).setValue(name);
  sheet.getRange(targetRow, COLS.members).setValue(members);
  sheet.getRange(targetRow, COLS.phone).setNumberFormat('@').setValue(phone);
  sheet.getRange(targetRow, COLS.inviteLink).setFormula(buildInviteFormula_(targetRow));
  sheet.getRange(targetRow, COLS.sendLink).setFormula(buildSendFormula_(targetRow));
  sheet.getRange(targetRow, COLS.status).setValue(status);
  sheet.getRange(targetRow, COLS.englishName).setValue(englishName);
  sheet.getRange(targetRow, COLS.eventGroup).setValue(group);

  if (status === 'Sent') {
    sheet.getRange(targetRow, COLS.sentAt).setValue(new Date()).setNumberFormat('dd-mmm-yyyy hh:mm am/pm');
  } else {
    sheet.getRange(targetRow, COLS.sentAt).clearContent().setNumberFormat('dd-mmm-yyyy hh:mm am/pm');
  }
  sheet.getRange(targetRow, COLS.select).setValue(false);
  sheet.getRange(targetRow, COLS.language).setValue(language);
  sheet.getRange(targetRow, COLS.hindiName).setValue(hindiName);

  // Ensure validation rules exist if adding past row 500
  if (targetRow > DEFAULT_DROPDOWN_END_ROW) {
    sheet.getRange(targetRow, COLS.members).setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.members));
    sheet.getRange(targetRow, COLS.status).setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.status));
    sheet.getRange(targetRow, COLS.eventGroup).setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.eventGroup));
    sheet.getRange(targetRow, COLS.language).setDataValidation(buildDropdownRule(DROPDOWN_OPTIONS.language));
    sheet.getRange(targetRow, COLS.select).setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  }

  SpreadsheetApp.flush();
  return { ok: true, guest: { row: targetRow, id: id, name: name || hindiName || englishName } };
}

/**
 * Updates an existing guest row cleanly after verifying row/ID match.
 */
function updateGuestInternal_(rowHint, expectedId, guest) {
  const sheet = getGuestsSheet_();
  ensureMinColumns_(sheet, COLS.hindiName);

  const row = resolveGuestRow_(rowHint, expectedId);

  const name = String(guest.name || '').trim();
  const englishName = String(guest.englishName || '').trim();
  const hindiName = String(guest.hindiName || '').trim();
  const language = normalizeLanguageLabel_(guest.language || DEFAULTS.language);

  if (!name && !englishName && !hindiName) {
    return { ok: false, error: 'Please keep at least one guest name (Gujarati, Hindi, or English).' };
  }

  const currentId = String(sheet.getRange(row, COLS.id).getValue() || '').trim();
  const newId = String(guest.id || currentId).trim();
  if (!newId) {
    return { ok: false, error: 'Guest ID cannot be blank.' };
  }

  if (newId !== currentId) {
    const idMap = buildIdToRowMap_(sheet);
    if (idMap[newId] && idMap[newId] !== row) {
      return { ok: false, error: 'Guest ID "' + newId + '" is already used on row ' + idMap[newId] + '.' };
    }
  }

  const membersRaw = String(guest.members || '').trim() || DEFAULTS.members;
  const members = membersRaw.replace(/^આપ\s+બંને$/, 'બંને') === 'બંને' ? 'બંને' : 'સહપરિવાર';
  const phone = normalizeIndianPhone_(guest.phone || '');
  const group = /morning/i.test(String(guest.group || '')) ? 'Morning' : 'All';
  const oldStatus = /^sent$/i.test(String(sheet.getRange(row, COLS.status).getValue() || '').trim())
    ? 'Sent'
    : 'Pending';
  const newStatus = guest.status
    ? (/^sent$/i.test(String(guest.status).trim()) ? 'Sent' : 'Pending')
    : oldStatus;

  sheet.getRange(row, COLS.id).setNumberFormat('@').setValue(newId);
  sheet.getRange(row, COLS.guestName).setValue(name);
  sheet.getRange(row, COLS.members).setValue(members);
  sheet.getRange(row, COLS.phone).setNumberFormat('@').setValue(phone);
  sheet.getRange(row, COLS.englishName).setValue(englishName);
  sheet.getRange(row, COLS.eventGroup).setValue(group);
  sheet.getRange(row, COLS.status).setValue(newStatus);
  sheet.getRange(row, COLS.language).setValue(language);
  sheet.getRange(row, COLS.hindiName).setValue(hindiName);

  // Keep multilingual Invite Link & Send on WhatsApp formulas synchronized
  sheet.getRange(row, COLS.inviteLink).setFormula(buildInviteFormula_(row));
  sheet.getRange(row, COLS.sendLink).setFormula(buildSendFormula_(row));

  if (oldStatus !== newStatus) {
    if (newStatus === 'Sent') {
      sheet.getRange(row, COLS.sentAt).setValue(new Date()).setNumberFormat('dd-mmm-yyyy hh:mm am/pm');
    } else {
      sheet.getRange(row, COLS.sentAt).clearContent();
    }
  }

  SpreadsheetApp.flush();
  return { ok: true, row: row, id: newId };
}

/**
 * Replaces E2:E<end> and F2:F<end> with multilingual formulas referencing Col L & Col M.
 */
function updateMultilingualFormulasInternal_() {
  const sheet = getGuestsSheet_();
  ensureMinColumns_(sheet, COLS.hindiName);

  const lastRow = sheet.getLastRow();
  const maxRows = sheet.getMaxRows();
  const targetEndRow = Math.max(lastRow, Math.min(maxRows, DEFAULT_DROPDOWN_END_ROW));
  if (targetEndRow <= HEADER_ROW) return HEADER_ROW;

  const eFormulas = [];
  const fFormulas = [];
  for (let r = HEADER_ROW + 1; r <= targetEndRow; r++) {
    eFormulas.push([buildInviteFormula_(r)]);
    fFormulas.push([buildSendFormula_(r)]);
  }

  sheet.getRange(HEADER_ROW + 1, COLS.inviteLink, eFormulas.length, 1).setFormulas(eFormulas);
  sheet.getRange(HEADER_ROW + 1, COLS.sendLink, fFormulas.length, 1).setFormulas(fFormulas);
  SpreadsheetApp.flush();
  return targetEndRow;
}

/**
 * Shared helper that fills blank dropdown cells with defaults for rows that
 * contain an ID (Col A) or any Name (Col B, H, or M).
 * Never overwrites existing valid selections ("બંને", "Sent", "Morning", "Hindi", "English").
 */
function fillBlankDefaultsForRows(sheet, startRow, numRows, normalizeOldMembers) {
  const counts = {
    membersUpdated: 0,
    statusUpdated: 0,
    groupUpdated: 0,
    languageUpdated: 0,
    membersNormalized: 0,
  };

  ensureMinColumns_(sheet, COLS.hindiName);
  const fullVals = sheet.getRange(startRow, 1, numRows, COLS.hindiName).getValues();

  const membersRange = sheet.getRange(startRow, COLS.members, numRows, 1);
  const statusRange = sheet.getRange(startRow, COLS.status, numRows, 1);
  const groupRange = sheet.getRange(startRow, COLS.eventGroup, numRows, 1);
  const langRange = sheet.getRange(startRow, COLS.language, numRows, 1);

  const membersVals = [];
  const statusVals = [];
  const groupVals = [];
  const langVals = [];

  let changedMembers = false;
  let changedStatus = false;
  let changedGroup = false;
  let changedLang = false;

  for (let i = 0; i < numRows; i++) {
    const r = fullVals[i];
    const hasIdentity =
      String(r[COLS.id - 1] || '').trim() !== '' ||
      String(r[COLS.guestName - 1] || '').trim() !== '' ||
      String(r[COLS.englishName - 1] || '').trim() !== '' ||
      String(r[COLS.hindiName - 1] || '').trim() !== '';

    let curMember = String(r[COLS.members - 1] || '').trim();
    let curStatus = String(r[COLS.status - 1] || '').trim();
    let curGroup = String(r[COLS.eventGroup - 1] || '').trim();
    let curLang = String(r[COLS.language - 1] || '').trim();

    if (normalizeOldMembers && /^આપ\s+બંને$/.test(curMember)) {
      curMember = 'બંને';
      changedMembers = true;
      counts.membersNormalized++;
    } else if (hasIdentity && curMember === '') {
      curMember = DEFAULTS.members;
      changedMembers = true;
      counts.membersUpdated++;
    }

    if (hasIdentity && curStatus === '') {
      curStatus = DEFAULTS.status;
      changedStatus = true;
      counts.statusUpdated++;
    }
    if (hasIdentity && curGroup === '') {
      curGroup = DEFAULTS.eventGroup;
      changedGroup = true;
      counts.groupUpdated++;
    }
    if (hasIdentity && curLang === '') {
      curLang = DEFAULTS.language;
      changedLang = true;
      counts.languageUpdated++;
    }

    membersVals.push([curMember]);
    statusVals.push([curStatus]);
    groupVals.push([curGroup]);
    langVals.push([curLang]);
  }

  if (changedMembers) membersRange.setValues(membersVals);
  if (changedStatus) statusRange.setValues(statusVals);
  if (changedGroup) groupRange.setValues(groupVals);
  if (changedLang) langRange.setValues(langVals);

  return counts;
}

/**
 * Generates Column E single-page guest Invite Link formula:
 *   Gujarati -> https://rajpokar.github.io/raj-jinal-wedding/?id=101
 *   Hindi    -> https://rajpokar.github.io/raj-jinal-wedding/?id=103&lang=hi
 *   English  -> https://rajpokar.github.io/raj-jinal-wedding/?id=104&lang=en
 */
function buildInviteFormula_(row) {
  const r = row;
  const isHi = 'OR(LOWER(TRIM(L' + r + '))="hindi",LOWER(TRIM(L' + r + '))="hi",TRIM(L' + r + ')="हिंदी",TRIM(L' + r + ')="हिन्दी")';
  const isEn = 'OR(LOWER(TRIM(L' + r + '))="english",LOWER(TRIM(L' + r + '))="en")';
  return (
    '=IF(A' + r + '="","","' + BASE_INVITE_URL + '?id="&A' + r +
    '&IF(' + isHi + ',"&lang=hi",IF(' + isEn + ',"&lang=en","")))'
  );
}

/**
 * Generates Column F multilingual WhatsApp formula with exact %F0%9F%99%8F bytes for 🙏.
 * Picks matching script name automatically: Col M (HI) -> Col H (EN) -> Col B (GU).
 * Always uses wedding wording for both "All" and "Morning" events.
 */
function buildSendFormula_(row) {
  const r = row;
  const isHi = 'OR(LOWER(TRIM(L' + r + '))="hindi",LOWER(TRIM(L' + r + '))="hi",TRIM(L' + r + ')="हिंदी",TRIM(L' + r + ')="हिन्दी")';
  const isEn = 'OR(LOWER(TRIM(L' + r + '))="english",LOWER(TRIM(L' + r + '))="en")';

  const nameHi = 'IF(TRIM(M' + r + ')<>"",TRIM(M' + r + '),IF(TRIM(H' + r + ')<>"",TRIM(H' + r + '),TRIM(B' + r + ')))';
  const nameEn = 'IF(TRIM(H' + r + ')<>"",TRIM(H' + r + '),IF(TRIM(B' + r + ')<>"",TRIM(B' + r + '),TRIM(M' + r + ')))';
  const nameGu = 'IF(TRIM(B' + r + ')<>"",TRIM(B' + r + '),IF(TRIM(H' + r + ')<>"",TRIM(H' + r + '),TRIM(M' + r + ')))';

  const beforeExpr =
    'IF(' + isHi + ',"जय लक्ष्मीनारायण *"&' + nameHi + '&"* ",' +
    'IF(' + isEn + ',"Jai Laxminarayan *"&' + nameEn + '&"* ",' +
    '"જય લક્ષ્મીનારાયણ *"&' + nameGu + '&"* "))';

  const afterExpr =
    'IF(' + isHi + ',CHAR(10)&CHAR(10)&"*चि. राज* और *चि. जीनल* के शुभ विवाह प्रसंग पर आपको सस्नेह निमंत्रण है।"&CHAR(10)&CHAR(10)&"निमंत्रण देखने के लिए यहाँ क्लिक करें:"&CHAR(10)&TRIM(E' + r + '),' +
    'IF(' + isEn + ',CHAR(10)&CHAR(10)&"You are cordially invited to the auspicious wedding of *Raj* & *Jinal*."&CHAR(10)&CHAR(10)&"Tap below to view your invitation:"&CHAR(10)&TRIM(E' + r + '),' +
    'CHAR(10)&CHAR(10)&"*ચિ. રાજ* અને *ચિ. જીનલ* નાં શુભ લગ્ન પ્રસંગે આપશ્રીને પધારવા ભાવભર્યું નિમંત્રણ છે."&CHAR(10)&CHAR(10)&"નિમંત્રણ જોવા અહીં ક્લિક કરો:"&CHAR(10)&TRIM(E' + r + ')))';

  return (
    '=IF(OR(AND(TRIM(B' + r + ')="",TRIM(H' + r + ')="",TRIM(M' + r + ')=""),D' + r + '="",E' + r + '=""),"",' +
    'HYPERLINK("https://api.whatsapp.com/send?phone="&REGEXREPLACE(TO_TEXT(D' + r + '),"[^0-9]","")' +
    '&"&text="&ENCODEURL(' + beforeExpr + ')&"%F0%9F%99%8F"&ENCODEURL(' + afterExpr + '),' +
    '"Send on WhatsApp"))'
  );
}

/**
 * Builds the localized WhatsApp message with %F0%9F%99%8F emoji slot (GU / HI / EN).
 * Always uses wedding wording for both "All" and "Morning" events.
 */
function buildMessageParts_(guestName, inviteLink, group, langCode) {
  const cleanName = String(guestName || '').trim();
  const cleanLink = String(inviteLink || '').trim();

  let beforeEmoji = '';
  let afterEmoji = '';

  if (langCode === 'hi') {
    beforeEmoji = 'जय लक्ष्मीनारायण *' + cleanName + '* ';
    afterEmoji =
      '\n\n*चि. राज* और *चि. जीनल* के शुभ विवाह प्रसंग पर आपको सस्नेह निमंत्रण है।\n\n' +
      'निमंत्रण देखने के लिए यहाँ क्लिक करें:\n' +
      cleanLink;
  } else if (langCode === 'en') {
    beforeEmoji = 'Jai Laxminarayan *' + cleanName + '* ';
    afterEmoji =
      '\n\nYou are cordially invited to the auspicious wedding of *Raj* & *Jinal*.\n\n' +
      'Tap below to view your invitation:\n' +
      cleanLink;
  } else {
    beforeEmoji = 'જય લક્ષ્મીનારાયણ *' + cleanName + '* ';
    afterEmoji =
      '\n\n*ચિ. રાજ* અને *ચિ. જીનલ* નાં શુભ લગ્ન પ્રસંગે આપશ્રીને પધારવા ભાવભર્યું નિમંત્રણ છે.\n\n' +
      'નિમંત્રણ જોવા અહીં ક્લિક કરો:\n' +
      cleanLink;
  }

  return {
    beforeEmoji: beforeEmoji,
    afterEmoji: afterEmoji,
    displayText: beforeEmoji + '🙏' + afterEmoji,
  };
}

/**
 * Builds WhatsApp deep link using explicit UTF-8 bytes for 🙏 (%F0%9F%99%8F).
 */
function buildWhatsAppUrl_(digitsPhone, parts, useWeb) {
  const base = useWeb
    ? 'https://web.whatsapp.com/send?phone='
    : 'https://api.whatsapp.com/send?phone=';
  return (
    base +
    encodeURIComponent(digitsPhone) +
    '&text=' +
    encodeURIComponent(parts.beforeEmoji) +
    '%F0%9F%99%8F' +
    encodeURIComponent(parts.afterEmoji)
  );
}

/**
 * Strips spaces/symbols from phone numbers; auto-prefixes 91 for 10-digit Indian mobiles.
 */
function normalizeIndianPhone_(raw) {
  const digits = String(raw || '').replace(/[^0-9]/g, '');
  if (digits.length === 10) return '91' + digits;
  return digits;
}

function ensureMinColumns_(sheet, minCols) {
  const cur = sheet.getMaxColumns();
  if (cur < minCols) {
    sheet.insertColumnsAfter(cur, minCols - cur);
  }
}

function getSavedTestPhone_() {
  const scriptVal = PropertiesService.getScriptProperties().getProperty(TEST_PHONE_PROP_KEY);
  if (scriptVal) return scriptVal;
  return PropertiesService.getUserProperties().getProperty(TEST_PHONE_PROP_KEY) || '';
}

function saveAdminPinHash_(pin) {
  const props = PropertiesService.getScriptProperties();
  const salt = Utilities.getUuid();
  const hash = hashPin_(pin, salt);
  props.setProperty(ADMIN_PIN_SALT_KEY, salt);
  props.setProperty(ADMIN_PIN_HASH_KEY, hash);
}

function verifyPin_(candidatePin) {
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty(ADMIN_PIN_SALT_KEY);
  const expectedHash = props.getProperty(ADMIN_PIN_HASH_KEY);

  if (!salt || !expectedHash) {
    return {
      ok: false,
      code: 'PIN_NOT_SET',
      error: 'Admin PIN is not configured yet. Open your Google Sheet -> Wedding Invites -> Set / Change Admin PIN.',
    };
  }

  const clean = String(candidatePin || '').trim();
  if (!clean) {
    return { ok: false, code: 'BAD_PIN', error: 'Please enter your Family PIN.' };
  }

  const actualHash = hashPin_(clean, salt);
  if (!safeEqual_(actualHash, expectedHash)) {
    return { ok: false, code: 'BAD_PIN', error: 'Incorrect Family PIN. Please try again.' };
  }

  return { ok: true };
}

function hashPin_(pin, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + pin,
    Utilities.Charset.UTF_8
  );
  return bytes
    .map(function (b) {
      const hex = (b & 0xff).toString(16);
      return hex.length === 1 ? '0' + hex : hex;
    })
    .join('');
}

function safeEqual_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

function buildIdToRowMap_(sheet) {
  const lastRow = sheet.getLastRow();
  const map = {};
  if (lastRow <= HEADER_ROW) return map;
  const ids = sheet.getRange(HEADER_ROW + 1, COLS.id, lastRow - HEADER_ROW, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    const id = String(ids[i][0] || '').trim();
    if (id && !map[id]) {
      map[id] = HEADER_ROW + 1 + i;
    }
  }
  return map;
}

function findLastGuestRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= HEADER_ROW) return HEADER_ROW;
  const colsToRead = Math.min(sheet.getMaxColumns(), COLS.hindiName);
  const vals = sheet.getRange(HEADER_ROW + 1, 1, lastRow - HEADER_ROW, colsToRead).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const r = vals[i];
    if (
      String(r[COLS.id - 1] || '').trim() !== '' ||
      String(r[COLS.guestName - 1] || '').trim() !== '' ||
      String(r[COLS.englishName - 1] || '').trim() !== '' ||
      (colsToRead >= COLS.hindiName && String(r[COLS.hindiName - 1] || '').trim() !== '')
    ) {
      return HEADER_ROW + 1 + i;
    }
  }
  return HEADER_ROW;
}

function getNextGuestId_(sheet) {
  const lastRow = sheet.getLastRow();
  let maxId = 100;
  if (lastRow > HEADER_ROW) {
    const ids = sheet.getRange(HEADER_ROW + 1, COLS.id, lastRow - HEADER_ROW, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const s = String(ids[i][0] || '').trim();
      if (/^\d+$/.test(s)) {
        const n = parseInt(s, 10);
        if (n > maxId) maxId = n;
      }
    }
  }
  return String(maxId + 1);
}

/**
 * Resolves a guest row safely by checking expectedId first so concurrent row
 * insertions/deletions in Google Sheets never edit the wrong guest.
 */
function resolveGuestRow_(rowHint, expectedId) {
  const sheet = getGuestsSheet_();
  const lastRow = sheet.getLastRow();
  const cleanId = String(expectedId || '').trim();
  const hint = Number(rowHint);

  if (hint >= HEADER_ROW + 1 && hint <= lastRow) {
    const idAtHint = String(sheet.getRange(hint, COLS.id).getValue() || '').trim();
    if (!cleanId || idAtHint === cleanId) {
      return hint;
    }
  }

  if (cleanId) {
    const map = buildIdToRowMap_(sheet);
    if (map[cleanId]) return map[cleanId];
  }

  throw new Error('Could not locate guest' + (cleanId ? ' #' + cleanId : '') + '. Refresh and try again.');
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getGuestsSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error('Tab "' + SHEET_NAME + '" was not found. Please check your sheet tab name.');
  }
  return sheet;
}

function setHeaderIfBlank_(sheet, colIndex, title) {
  const cell = sheet.getRange(HEADER_ROW, colIndex);
  if (String(cell.getValue()).trim() === '') {
    cell.setValue(title);
  }
}

function buildDropdownRule(options) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(options, true)
    .setAllowInvalid(true)
    .build();
}

/**
 * Renders the self-contained royal maroon & gold Send Queue Sidebar HTML (Multilingual v2.3).
 */
function getSendQueueHtml_(initialMode) {
  const safeMode = initialMode === 'single' ? 'single' : 'batch';
  return [
    '<!DOCTYPE html>',
    '<html lang="gu">',
    '<head>',
    '<meta charset="UTF-8">',
    '<link rel="preconnect" href="https://fonts.googleapis.com">',
    '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>',
    '<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Devanagari:wght@400;600;700&family=Noto+Sans+Gujarati:wght@400;500;600;700&family=Noto+Serif+Gujarati:wght@600;700&display=swap" rel="stylesheet">',
    '<style>',
    '  * { box-sizing: border-box; }',
    '  body { margin: 0; padding: 12px; background: #FDF8F0; color: #3D1A1A; font-family: "Noto Sans Gujarati", "Noto Sans Devanagari", system-ui, -apple-system, sans-serif; font-size: 13px; line-height: 1.45; }',
    '  .hdr { background: linear-gradient(135deg, #581111, #7A1C1C); color: #FDF8F0; border: 1.5px solid #E0A81E; border-radius: 14px; padding: 11px 12px; text-align: center; margin-bottom: 12px; }',
    '  .hdr-top { font-size: 10px; color: #F7D76B; font-weight: 700; letter-spacing: 0.2px; }',
    '  .hdr-title { font-family: "Noto Serif Gujarati", serif; font-size: 15px; font-weight: 700; margin: 2px 0 0; }',
    '  .card { background: #FFFDF8; border: 1px solid rgba(224, 168, 30, 0.55); border-radius: 14px; padding: 11px; margin-bottom: 10px; box-shadow: 0 2px 8px rgba(88, 17, 17, 0.06); }',
    '  .cream { background: #F7EFE0; }',
    '  .lbl { font-size: 11px; font-weight: 700; color: #7A1C1C; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 6px; }',
    '  .opt { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding: 7px 9px; border-radius: 10px; border: 1.5px solid rgba(224, 168, 30, 0.4); background: #fff; margin-bottom: 5px; cursor: pointer; font-size: 12px; }',
    '  .opt:hover { border-color: #7A1C1C; }',
    '  .opt.active { border-color: #7A1C1C; background: #FBF1DF; }',
    '  .opt-left { display: flex; align-items: center; gap: 7px; font-weight: 600; color: #3D1A1A; }',
    '  .badge { font-size: 10.5px; font-weight: 700; padding: 2px 7px; border-radius: 999px; background: rgba(122, 28, 28, 0.1); color: #7A1C1C; white-space: nowrap; }',
    '  .badge-gold { background: rgba(224, 168, 30, 0.25); color: #6E4B00; }',
    '  .badge-hi { background: #FFEDD5; color: #9A3412; }',
    '  .badge-en { background: #DBEAFE; color: #1E40AF; }',
    '  .badge-green { background: #DCFCE7; color: #166534; }',
    '  .badge-warn { background: #FEF3C7; color: #92400E; }',
    '  .stats { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; margin-bottom: 8px; text-align: center; }',
    '  .stat { background: #F7EFE0; border: 1px solid rgba(224, 168, 30, 0.45); border-radius: 10px; padding: 6px 4px; }',
    '  .stat-n { font-size: 17px; font-weight: 700; color: #7A1C1C; line-height: 1.1; }',
    '  .stat-k { font-size: 10px; color: #6E4B00; font-weight: 600; margin-top: 2px; }',
    '  .lang-strip { display: flex; justify-content: center; gap: 6px; margin-bottom: 10px; font-size: 10.5px; font-weight: 700; }',
    '  .chk-row { display: flex; align-items: flex-start; gap: 7px; font-size: 12px; margin: 6px 0; cursor: pointer; }',
    '  .chk-row input { margin-top: 2px; accent-color: #7A1C1C; }',
    '  .btn { display: inline-flex; align-items: center; justify-content: center; gap: 6px; width: 100%; padding: 9px 12px; border-radius: 10px; font-size: 13px; font-weight: 700; border: none; cursor: pointer; text-decoration: none; transition: opacity 0.15s, transform 0.1s; font-family: inherit; }',
    '  .btn:active { transform: scale(0.985); }',
    '  .btn:disabled { opacity: 0.45; cursor: not-allowed; }',
    '  .btn-maroon { background: #7A1C1C; color: #FDF8F0; }',
    '  .btn-maroon:hover:not(:disabled) { background: #581111; }',
    '  .btn-wa { background: #15803D; color: #FFFFFF; }',
    '  .btn-wa:hover { background: #166534; }',
    '  .btn-gold { background: #E0A81E; color: #3D1A1A; }',
    '  .btn-outline { background: #fff; color: #7A1C1C; border: 1.5px solid rgba(122, 28, 28, 0.35); }',
    '  .btn-outline:hover:not(:disabled) { background: #F7EFE0; }',
    '  .btn-sm { padding: 6px 9px; font-size: 12px; }',
    '  .row-3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 6px; }',
    '  .msg-box { background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 10px; padding: 9px; white-space: pre-wrap; word-break: break-word; font-size: 12px; color: #1F2937; max-height: 150px; overflow-y: auto; }',
    '  .list-mini { max-height: 120px; overflow-y: auto; font-size: 11.5px; margin: 4px 0 0; padding: 0; list-style: none; }',
    '  .list-mini li { padding: 4px 0; border-bottom: 1px dashed rgba(224, 168, 30, 0.45); display: flex; justify-content: space-between; gap: 6px; }',
    '  .list-mini li:last-child { border-bottom: none; }',
    '  .warn-box { background: #FEF3C7; border: 1px solid #F59E0B; color: #92400E; border-radius: 10px; padding: 8px 9px; font-size: 11.5px; margin-bottom: 8px; }',
    '  .err-box { background: #FEE2E2; border: 1px solid #EF4444; color: #991B1B; border-radius: 10px; padding: 8px 9px; font-size: 11.5px; margin-bottom: 8px; }',
    '  .inp { width: 100%; padding: 8px 10px; border-radius: 9px; border: 1.5px solid rgba(184, 130, 11, 0.6); font-size: 13px; background: #fff; color: #3D1A1A; font-family: inherit; }',
    '  .inp:focus { outline: none; border-color: #7A1C1C; }',
    '  .prog-wrap { background: #EDE2CC; border-radius: 999px; height: 8px; overflow: hidden; margin: 6px 0 8px; }',
    '  .prog-fill { background: linear-gradient(90deg, #7A1C1C, #E0A81E); height: 100%; width: 0%; transition: width 0.25s ease; }',
    '  .hidden { display: none !important; }',
    '  .muted { color: #6B5757; font-size: 11.5px; }',
    '  .mt6 { margin-top: 6px; }',
    '  .mt8 { margin-top: 8px; }',
    '  .guest-name { font-family: "Noto Serif Gujarati", "Noto Sans Devanagari", serif; font-size: 17px; font-weight: 700; color: #7A1C1C; margin: 2px 0; }',
    '</style>',
    '</head>',
    '<body>',
    '<div class="hdr">',
    '  <div class="hdr-top">|| શ્રી ગણેશાય નમઃ ||</div>',
    '  <div class="hdr-title">Wedding WhatsApp Queue</div>',
    '</div>',
    '<div id="globalError" class="err-box hidden"></div>',
    '<div id="loadingBox" class="card" style="text-align:center;">Loading guest list…</div>',

    '<!-- SCREEN 1: PICK BATCH -->',
    '<div id="viewSelect" class="hidden">',
    '  <div class="stats">',
    '    <div class="stat"><div class="stat-n" id="stTotal">0</div><div class="stat-k">Total</div></div>',
    '    <div class="stat"><div class="stat-n" id="stPending">0</div><div class="stat-k">Pending</div></div>',
    '    <div class="stat"><div class="stat-n" id="stSent">0</div><div class="stat-k">Sent</div></div>',
    '  </div>',
    '  <div class="lang-strip">',
    '    <span class="badge" id="stGu">GU: 0</span>',
    '    <span class="badge badge-hi" id="stHi">HI: 0</span>',
    '    <span class="badge badge-en" id="stEn">EN: 0</span>',
    '  </div>',
    '  <div class="card">',
    '    <div class="lbl">1. Choose Who to Send</div>',
    '    <div id="modeOptions"></div>',
    '    <label class="chk-row mt8"><input type="checkbox" id="chkSkipSent" checked><span>Skip guests already marked <b>Sent</b> (recommended)</span></label>',
    '    <label class="chk-row"><input type="checkbox" id="chkUseWeb"><span>Use <b>web.whatsapp.com</b> (if sending on PC browser)</span></label>',
    '  </div>',
    '  <div id="selectWarn" class="warn-box hidden"></div>',
    '  <button type="button" class="btn btn-maroon" id="btnReview">Review &amp; Confirm Batch →</button>',
    '  <button type="button" class="btn btn-outline btn-sm mt6" id="btnRefresh">↻ Refresh Counts &amp; Checkboxes</button>',
    '  <p class="muted mt8" style="text-align:center;">GU uses ?id=, HI uses ?id=...&amp;lang=hi, EN uses ?id=...&amp;lang=en.</p>',
    '</div>',

    '<!-- SCREEN 2: 4-STEP CONFIRMATION GATE -->',
    '<div id="viewConfirm" class="hidden">',
    '  <div class="card cream">',
    '    <div class="lbl">2. Confirm Before Starting</div>',
    '    <div id="confirmSummary" style="font-weight:700;font-size:14px;color:#7A1C1C;"></div>',
    '    <div id="confirmBreakdown" class="muted mt6"></div>',
    '    <ul id="confirmPreviewList" class="list-mini"></ul>',
    '  </div>',
    '  <div id="confirmWarnings" class="warn-box hidden"></div>',
    '  <div class="card">',
    '    <div class="lbl">Message Preview (First Guest)</div>',
    '    <div id="confirmMsgPreview" class="msg-box"></div>',
    '  </div>',
    '  <div class="card">',
    '    <div class="lbl">Optional: Test on My Number First</div>',
    '    <input type="text" id="testPhoneInput" class="inp" placeholder="e.g. 919673337175">',
    '    <a id="testWaLink" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-gold btn-sm mt6">Send Test to My WhatsApp</a>',
    '    <div id="testHint" class="muted mt6">Does not mark any guest as Sent.</div>',
    '  </div>',
    '  <div class="card" id="gateBox">',
    '    <div id="gateMulti" class="hidden">',
    '      <div class="lbl">Type <b>SEND</b> to Unlock Queue</div>',
    '      <input type="text" id="confirmTypeInput" class="inp" placeholder="Type SEND here" autocomplete="off">',
    '    </div>',
    '    <label id="gateSingle" class="chk-row hidden"><input type="checkbox" id="chkSingleConfirm"><span>Yes, open WhatsApp for this guest</span></label>',
    '  </div>',
    '  <button type="button" class="btn btn-maroon" id="btnStartQueue" disabled>Start Sending Queue</button>',
    '  <button type="button" class="btn btn-outline btn-sm mt6" id="btnBackToSelect">← Back</button>',
    '</div>',

    '<!-- SCREEN 3: ACTIVE SEND QUEUE -->',
    '<div id="viewQueue" class="hidden">',
    '  <div style="display:flex;justify-content:space-between;align-items:center;font-size:12px;font-weight:700;color:#7A1C1C;">',
    '    <span id="queueProgressText">Guest 1 of 1</span>',
    '    <span id="queueCountsText" class="muted">Sent: 0 • Skipped: 0</span>',
    '  </div>',
    '  <div class="prog-wrap"><div class="prog-fill" id="queueProgBar"></div></div>',
    '  <div class="card">',
    '    <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">',
    '      <span id="qIdPill" class="badge">#101</span>',
    '      <div style="display:flex;gap:4px;">',
    '        <span id="qLangPill" class="badge">GU</span>',
    '        <span id="qGroupPill" class="badge badge-gold">All</span>',
    '        <span id="qStatusPill" class="badge">Pending</span>',
    '      </div>',
    '    </div>',
    '    <div id="qName" class="guest-name mt6"></div>',
    '    <div id="qSub" class="muted"></div>',
    '    <div id="qAlreadySentWarn" class="warn-box hidden mt6"></div>',
    '    <div id="qMsg" class="msg-box mt8"></div>',
    '  </div>',
    '  <div id="queueError" class="err-box hidden"></div>',
    '  <a id="btnOpenWa" href="#" target="_blank" rel="noopener noreferrer" class="btn btn-wa">1. Open WhatsApp ↗</a>',
    '  <p class="muted" style="text-align:center;margin:4px 0 6px;">Press Send inside WhatsApp, then click below:</p>',
    '  <button type="button" class="btn btn-maroon" id="btnMarkSent">2. Mark Sent &amp; Next ✓</button>',
    '  <div class="row-3 mt6">',
    '    <button type="button" class="btn btn-outline btn-sm" id="btnPrev">← Back</button>',
    '    <button type="button" class="btn btn-outline btn-sm" id="btnSkip">Skip →</button>',
    '    <button type="button" class="btn btn-outline btn-sm" id="btnPause">Stop</button>',
    '  </div>',
    '</div>',

    '<!-- SCREEN 4: DONE / PAUSED SUMMARY -->',
    '<div id="viewDone" class="hidden">',
    '  <div class="card cream" style="text-align:center;">',
    '    <div style="font-size:28px;">🙏</div>',
    '    <div id="doneTitle" style="font-family:&quot;Noto Serif Gujarati&quot;,serif;font-size:17px;font-weight:700;color:#7A1C1C;">Queue Complete!</div>',
    '    <div class="stats mt8">',
    '      <div class="stat"><div class="stat-n" id="dnSent">0</div><div class="stat-k">Marked Sent</div></div>',
    '      <div class="stat"><div class="stat-n" id="dnSkipped">0</div><div class="stat-k">Skipped</div></div>',
    '      <div class="stat"><div class="stat-n" id="dnLeft">0</div><div class="stat-k">Remaining</div></div>',
    '    </div>',
    '    <p class="muted">Statuses and IST timestamps are saved in Columns G &amp; J of your Guests tab.</p>',
    '  </div>',
    '  <button type="button" class="btn btn-maroon" id="btnDoneRestart">Send Another Batch</button>',
    '</div>',

    '<script>',
    '  var INITIAL_MODE = ' + JSON.stringify(safeMode) + ';',
    '  var state = {',
    '    snapshot: null,',
    '    selectedMode: INITIAL_MODE === "single" ? "single" : "checked",',
    '    queue: [],',
    '    skippedPhone: [],',
    '    idx: 0,',
    '    sentCount: 0,',
    '    skipCount: 0,',
    '    markedRows: {},',
    '    saving: false',
    '  };',
    '  function $(id) { return document.getElementById(id); }',
    '  function showView(name) {',
    '    ["loadingBox","viewSelect","viewConfirm","viewQueue","viewDone"].forEach(function(id) {',
    '      $(id).classList.toggle("hidden", id !== name);',
    '    });',
    '  }',
    '  function showError(msg) {',
    '    var el = $("globalError");',
    '    if (!msg) { el.classList.add("hidden"); el.textContent = ""; return; }',
    '    el.textContent = msg; el.classList.remove("hidden");',
    '  }',
    '  function normalizePhone(raw) {',
    '    var d = String(raw || "").replace(/[^0-9]/g, "");',
    '    return d.length === 10 ? "91" + d : d;',
    '  }',
    '  function langShort(code) { return code === "hi" ? "HI" : (code === "en" ? "EN" : "GU"); }',
    '  function displayGuestName(g) {',
    '    if (g.langCode === "hi") return g.hindiName || g.englishName || g.name || g.id;',
    '    if (g.langCode === "en") return g.englishName || g.name || g.hindiName || g.id;',
    '    return g.name || g.englishName || g.hindiName || g.id;',
    '  }',
    '  function buildTestUrl(phone, sampleText, useWeb) {',
    '    var base = useWeb ? "https://web.whatsapp.com/send?phone=" : "https://api.whatsapp.com/send?phone=";',
    '    var marker = "🙏";',
    '    var pos = sampleText.indexOf(marker);',
    '    if (pos >= 0) {',
    '      return base + encodeURIComponent(phone) + "&text=" + encodeURIComponent(sampleText.slice(0, pos)) + "%F0%9F%99%8F" + encodeURIComponent(sampleText.slice(pos + marker.length));',
    '    }',
    '    return base + encodeURIComponent(phone) + "&text=" + encodeURIComponent(sampleText);',
    '  }',
    '  function getFilteredList(mode, skipSent) {',
    '    var snap = state.snapshot;',
    '    if (!snap) return { valid: [], invalid: [] };',
    '    var matched = snap.guests.filter(function(g) {',
    '      if (mode === "checked") return g.selected;',
    '      if (mode === "pending") return g.status === "Pending";',
    '      if (mode === "pendingAll") return g.status === "Pending" && g.group === "All";',
    '      if (mode === "pendingMorning") return g.status === "Pending" && g.group === "Morning";',
    '      if (mode === "pendingGu") return g.status === "Pending" && g.langCode === "gu";',
    '      if (mode === "pendingHi") return g.status === "Pending" && g.langCode === "hi";',
    '      if (mode === "pendingEn") return g.status === "Pending" && g.langCode === "en";',
    '      if (mode === "single") return snap.activeRow && g.row === snap.activeRow;',
    '      return false;',
    '    });',
    '    if (skipSent && mode !== "single") {',
    '      matched = matched.filter(function(g) { return g.status !== "Sent"; });',
    '    }',
    '    var valid = [], invalid = [];',
    '    matched.forEach(function(g) { if (g.phoneValid) valid.push(g); else invalid.push(g); });',
    '    return { valid: valid, invalid: invalid };',
    '  }',
    '  function renderSelectScreen() {',
    '    var snap = state.snapshot;',
    '    if (!snap) return;',
    '    $("stTotal").textContent = snap.counts.total;',
    '    $("stPending").textContent = snap.counts.pending;',
    '    $("stSent").textContent = snap.counts.sent;',
    '    $("stGu").textContent = "GU: " + (snap.counts.langGu || 0);',
    '    $("stHi").textContent = "HI: " + (snap.counts.langHi || 0);',
    '    $("stEn").textContent = "EN: " + (snap.counts.langEn || 0);',
    '    var activeGuest = snap.guests.find(function(g) { return snap.activeRow && g.row === snap.activeRow; });',
    '    if (state.selectedMode === "checked" && snap.counts.checked === 0 && INITIAL_MODE !== "single") {',
    '      state.selectedMode = "pending";',
    '    }',
    '    var skipSent = $("chkSkipSent").checked;',
    '    var defs = [',
    '      { key: "checked", label: "Checked rows (Col K)" },',
    '      { key: "pending", label: "All Pending guests" },',
    '      { key: "pendingAll", label: "Pending — Group: All" },',
    '      { key: "pendingMorning", label: "Pending — Morning Only" },',
    '      { key: "pendingGu", label: "Pending — Gujarati" },',
    '      { key: "pendingHi", label: "Pending — Hindi" },',
    '      { key: "pendingEn", label: "Pending — English" },',
    '      { key: "single", label: activeGuest ? "Selected row: " + displayGuestName(activeGuest) : "Selected row (click a guest row)" }',
    '    ];',
    '    var wrap = $("modeOptions");',
    '    wrap.innerHTML = "";',
    '    defs.forEach(function(d) {',
    '      var res = getFilteredList(d.key, skipSent);',
    '      var row = document.createElement("div");',
    '      row.className = "opt" + (state.selectedMode === d.key ? " active" : "");',
    '      var left = document.createElement("div");',
    '      left.className = "opt-left";',
    '      var radio = document.createElement("input");',
    '      radio.type = "radio"; radio.name = "batchMode"; radio.checked = state.selectedMode === d.key;',
    '      radio.style.accentColor = "#7A1C1C";',
    '      var txt = document.createElement("span"); txt.textContent = d.label;',
    '      left.appendChild(radio); left.appendChild(txt);',
    '      var badge = document.createElement("span"); badge.className = "badge";',
    '      badge.textContent = res.valid.length + (res.invalid.length ? " (+" + res.invalid.length + " no#)" : "");',
    '      row.appendChild(left); row.appendChild(badge);',
    '      row.addEventListener("click", function() { state.selectedMode = d.key; renderSelectScreen(); });',
    '      wrap.appendChild(row);',
    '    });',
    '    var cur = getFilteredList(state.selectedMode, skipSent);',
    '    var warn = $("selectWarn");',
    '    if (cur.valid.length === 0) {',
    '      warn.textContent = state.selectedMode === "checked" ? "No eligible checked guests found. Tick boxes in Column K or choose All Pending." : (state.selectedMode === "single" ? "Click any guest row (row 2+) in the sheet, then press Refresh Counts." : "No eligible pending guests with valid phone numbers in this filter.");',
    '      warn.classList.remove("hidden");',
    '      $("btnReview").disabled = true;',
    '    } else {',
    '      warn.classList.add("hidden");',
    '      $("btnReview").disabled = false;',
    '      $("btnReview").textContent = "Review " + cur.valid.length + (cur.valid.length === 1 ? " Guest →" : " Guests →");',
    '    }',
    '    showView("viewSelect");',
    '  }',
    '  function updateTestLink() {',
    '    var input = $("testPhoneInput").value;',
    '    var norm = normalizePhone(input);',
    '    var useWeb = $("chkUseWeb").checked;',
    '    var sample = state.queue[0] ? state.queue[0].messageText : "જય લક્ષ્મીનારાયણ *ટેસ્ટ* 🙏";',
    '    var link = $("testWaLink");',
    '    if (norm.length >= 10 && norm.length <= 15) {',
    '      link.href = buildTestUrl(norm, sample, useWeb);',
    '      link.style.opacity = "1"; link.style.pointerEvents = "auto";',
    '      $("testHint").textContent = "Ready to send preview to +" + norm + " (does not mark any guest Sent).";',
    '    } else {',
    '      link.href = "#";',
    '      link.style.opacity = "0.5"; link.style.pointerEvents = "none";',
    '      $("testHint").textContent = "Enter your number with country code (e.g. 919673337175).";',
    '    }',
    '  }',
    '  function updateConfirmGate() {',
    '    var isMulti = state.queue.length >= 2;',
    '    var ready = isMulti ? ($("confirmTypeInput").value.trim().toUpperCase() === "SEND") : $("chkSingleConfirm").checked;',
    '    $("btnStartQueue").disabled = !ready;',
    '  }',
    '  function openConfirmScreen() {',
    '    var skipSent = $("chkSkipSent").checked;',
    '    var res = getFilteredList(state.selectedMode, skipSent);',
    '    state.queue = res.valid;',
    '    state.skippedPhone = res.invalid;',
    '    if (state.queue.length === 0) return;',
    '    var allCnt = 0, mornCnt = 0, guCnt = 0, hiCnt = 0, enCnt = 0, alreadySentCnt = 0;',
    '    state.queue.forEach(function(g) {',
    '      if (g.group === "Morning") mornCnt++; else allCnt++;',
    '      if (g.langCode === "hi") hiCnt++; else if (g.langCode === "en") enCnt++; else guCnt++;',
    '      if (g.status === "Sent") alreadySentCnt++;',
    '    });',
    '    $("confirmSummary").textContent = "Ready to queue " + state.queue.length + (state.queue.length === 1 ? " guest" : " guests");',
    '    $("confirmBreakdown").textContent = allCnt + " All • " + mornCnt + " Morning  |  " + guCnt + " GU • " + hiCnt + " HI • " + enCnt + " EN";',
    '    var ul = $("confirmPreviewList"); ul.innerHTML = "";',
    '    state.queue.slice(0, 6).forEach(function(g) {',
    '      var li = document.createElement("li");',
    '      var s1 = document.createElement("span"); s1.textContent = "#" + g.id + " " + displayGuestName(g);',
    '      var s2 = document.createElement("span"); s2.className = "muted"; s2.textContent = langShort(g.langCode) + " • " + g.group + (g.status === "Sent" ? " • Sent" : "");',
    '      li.appendChild(s1); li.appendChild(s2); ul.appendChild(li);',
    '    });',
    '    if (state.queue.length > 6) {',
    '      var more = document.createElement("li"); more.className = "muted";',
    '      more.textContent = "+ " + (state.queue.length - 6) + " more guests in queue";',
    '      ul.appendChild(more);',
    '    }',
    '    var warns = [];',
    '    if (state.skippedPhone.length > 0) warns.push(state.skippedPhone.length + " guest(s) skipped due to missing/invalid WhatsApp number.");',
    '    if (alreadySentCnt > 0) warns.push("Warning: " + alreadySentCnt + " guest(s) in this batch are ALREADY marked Sent.");',
    '    if (warns.length) { $("confirmWarnings").textContent = warns.join(" "); $("confirmWarnings").classList.remove("hidden"); } else { $("confirmWarnings").classList.add("hidden"); }',
    '    $("confirmMsgPreview").textContent = state.queue[0].messageText;',
    '    $("testPhoneInput").value = state.snapshot.testPhone || "";',
    '    updateTestLink();',
    '    $("confirmTypeInput").value = "";',
    '    $("chkSingleConfirm").checked = false;',
    '    $("gateMulti").classList.toggle("hidden", state.queue.length < 2);',
    '    $("gateSingle").classList.toggle("hidden", state.queue.length >= 2);',
    '    updateConfirmGate();',
    '    showView("viewConfirm");',
    '  }',
    '  function renderCurrentQueueItem() {',
    '    if (state.idx >= state.queue.length) { renderDoneScreen(true); return; }',
    '    var g = state.queue[state.idx];',
    '    var total = state.queue.length;',
    '    var pct = Math.round(((state.idx + 1) / total) * 100);',
    '    $("queueProgressText").textContent = "Guest " + (state.idx + 1) + " of " + total;',
    '    $("queueCountsText").textContent = "Sent: " + state.sentCount + " • Skipped: " + state.skipCount;',
    '    $("queueProgBar").style.width = pct + "%";',
    '    $("qIdPill").textContent = "#" + g.id;',
    '    $("qLangPill").textContent = langShort(g.langCode);',
    '    $("qLangPill").className = "badge " + (g.langCode === "hi" ? "badge-hi" : (g.langCode === "en" ? "badge-en" : ""));',
    '    $("qGroupPill").textContent = g.group;',
    '    var isNowSent = !!state.markedRows[g.row] || g.status === "Sent";',
    '    $("qStatusPill").textContent = isNowSent ? "Sent" : "Pending";',
    '    $("qStatusPill").className = "badge " + (isNowSent ? "badge-green" : "badge-warn");',
    '    $("qName").textContent = displayGuestName(g);',
    '    $("qSub").textContent = g.language + " • +" + g.phone + " • " + g.members;',
    '    var warn = $("qAlreadySentWarn");',
    '    if (isNowSent) { warn.textContent = "Already marked Sent" + (g.sentAt ? " on " + g.sentAt : "") + " — avoid duplicate sending unless intended."; warn.classList.remove("hidden"); } else { warn.classList.add("hidden"); }',
    '    $("qMsg").textContent = g.messageText;',
    '    $("btnOpenWa").href = $("chkUseWeb").checked ? g.webUrl : g.apiUrl;',
    '    $("btnOpenWa").textContent = "1. Open WhatsApp ↗";',
    '    $("btnMarkSent").disabled = state.saving;',
    '    $("btnMarkSent").textContent = state.markedRows[g.row] ? "Next Guest →" : "2. Mark Sent & Next ✓";',
    '    $("btnPrev").disabled = state.idx === 0 || state.saving;',
    '    $("queueError").classList.add("hidden");',
    '    showView("viewQueue");',
    '  }',
    '  function renderDoneScreen(completed) {',
    '    var rem = Math.max(0, state.queue.length - state.sentCount - state.skipCount);',
    '    $("doneTitle").textContent = completed ? "Queue Complete!" : "Queue Paused";',
    '    $("dnSent").textContent = state.sentCount;',
    '    $("dnSkipped").textContent = state.skipCount;',
    '    $("dnLeft").textContent = completed ? 0 : rem;',
    '    showView("viewDone");',
    '  }',
    '  function loadSnapshot() {',
    '    showError("");',
    '    showView("loadingBox");',
    '    google.script.run.withSuccessHandler(function(snap) {',
    '      state.snapshot = snap;',
    '      renderSelectScreen();',
    '    }).withFailureHandler(function(err) {',
    '      showError("Could not load Guests tab: " + (err && err.message ? err.message : err));',
    '      showView("viewSelect");',
    '    }).getInviteSnapshot();',
    '  }',
    '  $("chkSkipSent").addEventListener("change", renderSelectScreen);',
    '  $("chkUseWeb").addEventListener("change", function() { if (!$("viewConfirm").classList.contains("hidden")) updateTestLink(); });',
    '  $("btnRefresh").addEventListener("click", loadSnapshot);',
    '  $("btnReview").addEventListener("click", openConfirmScreen);',
    '  $("btnBackToSelect").addEventListener("click", renderSelectScreen);',
    '  $("testPhoneInput").addEventListener("input", updateTestLink);',
    '  $("testWaLink").addEventListener("click", function() {',
    '    var norm = normalizePhone($("testPhoneInput").value);',
    '    if (norm.length >= 10) { google.script.run.saveTestPhone(norm); }',
    '  });',
    '  $("confirmTypeInput").addEventListener("input", updateConfirmGate);',
    '  $("chkSingleConfirm").addEventListener("change", updateConfirmGate);',
    '  $("btnStartQueue").addEventListener("click", function() {',
    '    state.idx = 0; state.sentCount = 0; state.skipCount = 0; state.markedRows = {};',
    '    renderCurrentQueueItem();',
    '  });',
    '  $("btnOpenWa").addEventListener("click", function() {',
    '    $("btnOpenWa").textContent = "Opened — Send in WhatsApp ✓";',
    '  });',
    '  $("btnMarkSent").addEventListener("click", function() {',
    '    if (state.saving) return;',
    '    var g = state.queue[state.idx];',
    '    if (!g) return;',
    '    if (state.markedRows[g.row]) { state.idx++; renderCurrentQueueItem(); return; }',
    '    state.saving = true;',
    '    $("btnMarkSent").disabled = true;',
    '    $("btnMarkSent").textContent = "Saving…";',
    '    $("queueError").classList.add("hidden");',
    '    google.script.run.withSuccessHandler(function(res) {',
    '      state.saving = false;',
    '      state.markedRows[g.row] = true;',
    '      g.status = "Sent"; g.sentAt = res.sentAt; g.selected = false;',
    '      state.sentCount++;',
    '      state.idx++;',
    '      renderCurrentQueueItem();',
    '    }).withFailureHandler(function(err) {',
    '      state.saving = false;',
    '      $("btnMarkSent").disabled = false;',
    '      $("btnMarkSent").textContent = "2. Mark Sent & Next ✓";',
    '      $("queueError").textContent = "Failed to save Status: " + (err && err.message ? err.message : err);',
    '      $("queueError").classList.remove("hidden");',
    '    }).markGuestSent(g.row, true);',
    '  });',
    '  $("btnPrev").addEventListener("click", function() { if (state.idx > 0) { state.idx--; renderCurrentQueueItem(); } });',
    '  $("btnSkip").addEventListener("click", function() { state.skipCount++; state.idx++; renderCurrentQueueItem(); });',
    '  $("btnPause").addEventListener("click", function() { renderDoneScreen(false); });',
    '  $("btnDoneRestart").addEventListener("click", loadSnapshot);',
    '  loadSnapshot();',
    '</script>',
    '</body>',
    '</html>'
  ].join('\n');
}