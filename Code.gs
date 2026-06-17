/**
 * Bulk Column Protection Manager for Google Sheets
 * ------------------------------------------------------------------
 * Locks (or unlocks) specified columns across every Google Sheet in a
 * Drive folder, restricting edit access to a whitelist of users.
 *
 * Features
 *   - Custom menu + HTML sidebar control panel (GUI)
 *   - APPLY protections  /  REMOVE protections (two modes)
 *   - Dry-run (preview) mode that reports changes without touching files
 *   - Idempotent: re-running APPLY refreshes instead of stacking duplicates
 *   - Optional subfolder recursion
 *   - Per-file error isolation (one bad file won't abort the batch)
 *   - Skips the control-panel spreadsheet so you never lock yourself out
 *   - Email + column validation before anything runs
 *
 * Two files in the Apps Script project:
 *   Code.gs        <- this file
 *   Sidebar.html   <- the GUI
 *
 * @author  RiShiPrajapati
 * @license MIT
 */

/** @OnlyCurrentDoc */

// ----------------------------------------------------------------------------
// Constants
// ----------------------------------------------------------------------------
const MENU_NAME = '🔒 Permissions Manager';
const PROTECTION_TAG = 'Admin Lock';            // marks protections this tool owns
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

const CFG = {
  folder:  'B1',
  scope:   'B2',
  columns: 'B3',
  emails:  'B4'
};

// ----------------------------------------------------------------------------
// Menu / entry points
// ----------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_NAME)
    .addItem('Open Control Panel', 'showSidebar')
    .addSeparator()
    .addItem('Apply Protections (from config cells)', 'runApplyFromCells')
    .addItem('Remove Protections (from config cells)', 'runRemoveFromCells')
    .addSeparator()
    .addItem('Set Up / Reset Config Sheet', 'setupConfigSheet')
    .addItem('About', 'showAbout')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Permissions Manager')
    .setWidth(330);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showAbout() {
  SpreadsheetApp.getUi().alert(
    'Bulk Column Protection Manager',
    'Locks / unlocks columns across every Google Sheet in a Drive folder.\n\n' +
    'Use "Open Control Panel" for the GUI, or fill cells B1–B4 and run from this menu.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

// ----------------------------------------------------------------------------
// Menu-driven runs (read config from cells B1–B4)
// ----------------------------------------------------------------------------
function runApplyFromCells()  { runFromCells_('apply'); }
function runRemoveFromCells() { runFromCells_('remove'); }

function runFromCells_(mode) {
  const ui = SpreadsheetApp.getUi();
  const job = buildJob_(readConfigFromSheet_());

  if (job.errors.length) {
    ui.alert('Configuration Error', '• ' + job.errors.join('\n• '), ui.ButtonSet.OK);
    return;
  }

  if (mode === 'remove') {
    const resp = ui.alert(
      'Confirm removal',
      'This will remove column protections from sheets in the folder. Continue?',
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
  }

  const result = processFolder_(job, mode);
  ui.alert(mode === 'apply' ? 'Apply complete' : 'Removal complete',
           formatSummary_(result), ui.ButtonSet.OK);
}

// ----------------------------------------------------------------------------
// GUI-callable endpoints (invoked by Sidebar.html via google.script.run)
// ----------------------------------------------------------------------------
/** Returns the current B1–B4 values so the form can pre-fill. */
function loadConfigForGui() {
  return readConfigFromSheet_();
}

/** Writes the form values back into B1–B4. */
function saveConfigFromGui(payload) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.getRange(CFG.folder).setValue(payload.folderUrl || '');
  sheet.getRange(CFG.scope).setValue(payload.sheetScope || '');
  sheet.getRange(CFG.columns).setValue(payload.columns || '');
  sheet.getRange(CFG.emails).setValue(payload.emails || '');
  return true;
}

/**
 * Main GUI runner. payload = {mode, folderUrl, sheetScope, columns, emails,
 * includeSubfolders, dryRun, removeEverything}. Throws on bad config so the
 * sidebar's failure handler can surface the message.
 */
function runFromGui(payload) {
  const job = buildJob_(payload);
  if (job.errors.length) throw new Error(job.errors.join(' • '));
  job.includeSubfolders = !!payload.includeSubfolders;
  job.dryRun            = !!payload.dryRun;
  job.removeEverything  = !!payload.removeEverything;
  return processFolder_(job, payload.mode === 'remove' ? 'remove' : 'apply');
}

// ----------------------------------------------------------------------------
// Config parsing / validation
// ----------------------------------------------------------------------------
function readConfigFromSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  return {
    folderUrl:  sheet.getRange(CFG.folder).getValue().toString().trim(),
    sheetScope: sheet.getRange(CFG.scope).getValue().toString().trim(),
    columns:    sheet.getRange(CFG.columns).getValue().toString().trim(),
    emails:     sheet.getRange(CFG.emails).getValue().toString().trim()
  };
}

/** Validates raw config and returns a normalized job object (+ errors[]). */
function buildJob_(c) {
  const errors = [];

  const folderMatch = (c.folderUrl || '').match(/[-\w]{25,}/);
  if (!folderMatch) errors.push('Cell B1: invalid Google Drive folder link or ID.');

  const scope = (c.sheetScope || '').trim();
  if (!scope) errors.push('Cell B2: enter "All Sheets" or a specific sheet/tab name.');

  // Columns
  let columns = [];
  const rawCols = (c.columns || '').split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
  columns = rawCols.filter((v, i) => rawCols.indexOf(v) === i);          // dedupe
  const badCols = columns.filter(col => !/^[A-Z]+$/.test(col));
  if (!columns.length) errors.push('Cell B3: provide at least one column letter (e.g. A, C, F).');
  if (badCols.length)  errors.push('Cell B3: invalid column letters: ' + badCols.join(', ') + '.');
  columns = columns.filter(col => /^[A-Z]+$/.test(col));

  // Emails
  const rawEmails = (c.emails || '').split(',').map(s => s.trim()).filter(Boolean);
  const emails = rawEmails.filter((v, i) => rawEmails.indexOf(v) === i);
  const badEmails = emails.filter(e => !EMAIL_RE.test(e));
  if (!emails.length) errors.push('Cell B4: provide at least one authorized email.');
  if (badEmails.length) errors.push('Cell B4: invalid email(s): ' + badEmails.join(', ') + '.');

  return {
    folderId: folderMatch ? folderMatch[0] : null,
    sheetScope: scope,
    isAllSheets: scope.toLowerCase() === 'all sheets',
    columns: columns,
    emails: emails.filter(e => EMAIL_RE.test(e)),
    includeSubfolders: false,
    dryRun: false,
    removeEverything: false,
    errors: errors
  };
}

// ----------------------------------------------------------------------------
// Core batch processor
// ----------------------------------------------------------------------------
function processFolder_(job, mode) {
  const result = {
    mode: mode, dryRun: !!job.dryRun,
    filesProcessed: 0, filesFailed: 0, filesSkipped: 0,
    applied: 0, removed: 0, log: [], errors: []
  };

  const hostId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const me = Session.getEffectiveUser().getEmail();

  // Build a queue of folders (optionally recursing into subfolders).
  let queue;
  try {
    queue = [DriveApp.getFolderById(job.folderId)];
  } catch (e) {
    result.errors.push('Could not open folder: ' + e.message);
    return result;
  }

  while (queue.length) {
    const folder = queue.shift();

    if (job.includeSubfolders) {
      const subs = folder.getFolders();
      while (subs.hasNext()) queue.push(subs.next());
    }

    const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
    while (files.hasNext()) {
      const file = files.next();

      if (file.getId() === hostId) {
        result.filesSkipped++;
        result.log.push('Skipped control-panel file: ' + file.getName());
        continue;
      }

      try {
        const ss = SpreadsheetApp.open(file);
        const targets = job.isAllSheets
          ? ss.getSheets()
          : (ss.getSheetByName(job.sheetScope) ? [ss.getSheetByName(job.sheetScope)] : []);

        if (!targets.length) {
          result.log.push('No matching tab in: ' + file.getName());
        }

        targets.forEach(function (sheet) {
          if (mode === 'apply') applyToSheet_(sheet, job, me, result);
          else                  removeFromSheet_(sheet, job, result);
        });

        result.filesProcessed++;
        result.log.push((job.dryRun ? '[dry-run] ' : '') + 'Processed: ' + file.getName());
      } catch (e) {
        result.filesFailed++;
        result.errors.push(file.getName() + ': ' + e.message);
      }
    }
  }

  return result;
}

// ----------------------------------------------------------------------------
// Per-sheet operations
// ----------------------------------------------------------------------------
function applyToSheet_(sheet, job, me, result) {
  // Idempotent: clear this tool's previous protections first.
  removeOurProtections_(sheet, false);

  job.columns.forEach(function (col) {
    try {
      if (job.dryRun) { result.applied++; return; }

      const range = sheet.getRange(col + ':' + col);
      const p = range.protect().setDescription(PROTECTION_TAG + ': Column ' + col);

      // Drop everyone currently allowed (except ourselves/owner, which can't be removed).
      const toRemove = p.getEditors().map(function (u) { return u.getEmail(); })
                        .filter(function (e) { return e && e !== me; });
      if (toRemove.length) p.removeEditors(toRemove);

      // Add the whitelist.
      if (job.emails.length) p.addEditors(job.emails);

      // Block domain-wide edit access.
      if (p.canDomainEdit()) p.setDomainEdit(false);

      result.applied++;
    } catch (e) {
      result.errors.push(sheet.getParent().getName() + ' / ' + sheet.getName() +
                         ' / col ' + col + ': ' + e.message);
    }
  });
}

function removeFromSheet_(sheet, job, result) {
  const count = removeOurProtections_(sheet, job.removeEverything, job.dryRun);
  result.removed += count;
}

/**
 * Removes RANGE + SHEET protections from a sheet.
 *   removeEverything=false -> only protections this tool created (tagged)
 *   removeEverything=true  -> every protection on the sheet
 * When dryRun is true, counts but does not remove.
 * Returns the number removed (or that would be removed).
 */
function removeOurProtections_(sheet, removeEverything, dryRun) {
  const protections = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
                      .concat(sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET));
  let n = 0;
  protections.forEach(function (p) {
    const desc = p.getDescription() || '';
    const mine = desc.indexOf(PROTECTION_TAG) === 0;
    if (removeEverything || mine) {
      if (!dryRun) p.remove();
      n++;
    }
  });
  return n;
}

// ----------------------------------------------------------------------------
// Helpers
// ----------------------------------------------------------------------------
function formatSummary_(r) {
  const lines = [];
  if (r.dryRun) lines.push('DRY RUN — no changes were made.\n');
  lines.push('Files processed: ' + r.filesProcessed);
  if (r.filesSkipped) lines.push('Files skipped: ' + r.filesSkipped);
  if (r.filesFailed)  lines.push('Files failed: ' + r.filesFailed);
  if (r.mode === 'apply') lines.push('Protections applied: ' + r.applied);
  else                    lines.push('Protections removed: ' + r.removed);
  if (r.errors.length) lines.push('\nErrors:\n• ' + r.errors.slice(0, 10).join('\n• '));
  return lines.join('\n');
}

// ----------------------------------------------------------------------------
// Config sheet builder
// ----------------------------------------------------------------------------
function setupConfigSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

  const labels = [
    ['Drive Folder Link / ID', ''],
    ['Sheet Scope',            'All Sheets'],
    ['Columns to Protect',     'A, C, F'],
    ['Authorized Emails',      'you@example.com']
  ];
  sheet.getRange('A1:B4').setValues(labels);

  sheet.getRange('A1:A4').setFontWeight('bold').setBackground('#f1f3f4');
  sheet.setColumnWidth(1, 180);
  sheet.setColumnWidth(2, 380);

  sheet.getRange(CFG.folder).setNote('Paste the full Drive folder URL or just the folder ID.');
  sheet.getRange(CFG.scope).setNote('Type "All Sheets" to cover every tab, or an exact tab name.');
  sheet.getRange(CFG.columns).setNote('Comma-separated column letters, e.g. A, C, F.');
  sheet.getRange(CFG.emails).setNote('Comma-separated emails allowed to edit the locked columns.');

  SpreadsheetApp.getUi().alert('Config sheet ready. Fill in B1–B4, then open the Control Panel.');
}
