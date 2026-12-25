/**
 * SF Esports Arena — website registration → Google Sheets sync
 *
 * Reads ONLY the "Form Responses 1" worksheet. It never enumerates or touches
 * any other tab. Install with installTournamentSheetSync().
 *
 * Required Script Properties (Apps Script → Project Settings → Script properties):
 *   SUPABASE_URL = https://<project-ref>.supabase.co
 *   SUPABASE_SERVICE_ROLE_KEY = <service role key>
 *
 * Restrict Apps Script project editors: project editors can access its secrets.
 */

const SF_SYNC = Object.freeze({
  SPREADSHEET_ID: '1Qf7WwlHzsF8-LcWNfHK2ibzHW5rXCa7eKLdVd4WK-4I',
  MLBB_SPREADSHEET_ID: '11ml6f-hwei92MELE-B5PgPREG_Z1VfyO_V9Iz4dUXMA',
  SHEET_NAME: 'Form Responses 1',
  BUCKET: 'arena-registration-proofs',
  PAGE_SIZE: 50,
  LOCK_WAIT_MS: 25000
});

function installTournamentSheetSync() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SUPABASE_URL') || !props.getProperty('SUPABASE_SERVICE_ROLE_KEY')) {
    throw new Error('Set SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY in Script Properties first.');
  }
  const ss = SpreadsheetApp.openById(SF_SYNC.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SF_SYNC.SHEET_NAME);
  if (!sheet) throw new Error('The Free Fire Form Responses 1 tab was not found. No other tab was changed.');
  validateResponseHeaders_(sheet);
  const mlbbSpreadsheet = SpreadsheetApp.openById(SF_SYNC.MLBB_SPREADSHEET_ID);
  const mlbbSheet = mlbbSpreadsheet.getSheetByName(SF_SYNC.SHEET_NAME);
  if (!mlbbSheet) throw new Error('The MLBB Form Responses 1 tab was not found.');
  const mlbbHeaders = mlbbSheet.getRange(1, 1, 1, mlbbSheet.getLastColumn()).getDisplayValues()[0];
  if (mlbbHeaders.filter(value => String(value || '').trim()).length < 10) {
    throw new Error('The MLBB Form Responses 1 tab does not contain the expected registration headers.');
  }
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncTournamentRegistrations')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncTournamentRegistrations').timeBased().everyMinutes(1).create();
  Logger.log('Installed one-minute registration sync trigger for Form Responses 1.');
}

function syncTournamentRegistrations() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(SF_SYNC.LOCK_WAIT_MS)) return;
  try {
    syncWebsiteRegistrationsToSheets_();
    syncSpreadsheetRegistrationsToWebsite_();
  } finally {
    lock.releaseLock();
  }
}

/** Website → each registration sheet linked to its tournament. */
function syncWebsiteRegistrationsToSheets_() {
  const linkedTournaments = supabaseRequest_(
    '/rest/v1/arena_tournaments?status=eq.published&form_source_url=not.is.null&select=id,name,form_source_url,form_source_tab_name,form_template_key,form_schema,game_starts_at,expiry_hours&limit=100',
    'get'
  ) || [];
  if (!linkedTournaments.length) return;
  const eligibleTournaments = uniqueSheetLinkedTournaments_(linkedTournaments.filter(isTournamentSheetSyncActive_));
  if (!eligibleTournaments.length) return;
  const tournamentById = new Map(eligibleTournaments.map(t => [t.id, t]));
  const tournamentIds = eligibleTournaments.map(t => t.id);
  const registrations = supabaseRequest_(
    '/rest/v1/arena_tournament_registrations?sheet_synced_at=is.null&tournament_id=in.(' + tournamentIds.join(',') + ')' +
    '&select=id,created_at,submitter_email,team_name,team_logo_url,answers,proof_paths,tournament_id&order=created_at.asc&limit=' + SF_SYNC.PAGE_SIZE,
    'get'
  ) || [];
  registrations.forEach(reg => {
    try {
      const tournament = tournamentById.get(reg.tournament_id);
      if (!tournament) return;
      const parsed = parseSheetReference_(tournament.form_source_url);
      const spreadsheet = SpreadsheetApp.openById(parsed.spreadsheetId);
      let sheet = parsed.gid === null ? null : spreadsheet.getSheets().find(s => String(s.getSheetId()) === String(parsed.gid));
      if (!sheet && tournament.form_source_tab_name) sheet = spreadsheet.getSheetByName(tournament.form_source_tab_name);
      if (!sheet) sheet = spreadsheet.getSheetByName(SF_SYNC.SHEET_NAME) || spreadsheet.getSheets()[0];
      if (!sheet) throw new Error('No worksheet tab found in the linked spreadsheet.');
      const values = sheet.getDataRange().getDisplayValues();
      if (!values.length) throw new Error('The linked worksheet has no header row.');
      const headerIndex = values.findIndex(row => row.filter(v => String(v || '').trim()).length >= 2);
      if (headerIndex < 0) throw new Error('Could not detect the linked sheet header row.');
      const headers = values[headerIndex].map(v => String(v || '').trim());
      const fields = loadTournamentFields_(tournament);
      const mapped = fields.map(field => ({ field: field, column: resolveFieldColumn_(headers, field) })).filter(item => item.column >= 0);
      const teamColumn = mapped.find(item => item.field.field_key === 'team_name')?.column;
      if (teamColumn === undefined) throw new Error('The linked sheet must have a Team Name column.');
      const emailColumn = findHeaderColumn_(headers, /email|e-mail/i);
      const timestampColumn = findHeaderColumn_(headers, /timestamp|submittedat|submissiondate/i);
      const existingRow = findExistingWebsiteRow_(sheet, reg, headers, headerIndex, teamColumn, emailColumn, timestampColumn);
      if (existingRow) {
        markSynced_(reg.id, sheet.getSheetId() + ':' + existingRow);
        return;
      }
      const row = new Array(headers.length).fill('');
      if (timestampColumn >= 0) row[timestampColumn] = new Date(reg.created_at);
      if (emailColumn >= 0) row[emailColumn] = reg.submitter_email || '';
      const answers = reg.answers || {}, proofs = reg.proof_paths || {};
      mapped.forEach(item => {
        const key = String(item.field.field_key || '');
        let value = key === 'team_name' ? reg.team_name : key === 'team_logo' ? reg.team_logo_url : (answers[key] || proofs[key] || '');
        if (item.field.field_type === 'file' && value) value = copyProofToDrive_(value, reg.id + '-' + key);
        row[item.column] = value;
      });
      sheet.appendRow(row);
      markSynced_(reg.id, sheet.getSheetId() + ':' + sheet.getLastRow());
    } catch (err) {
      markSyncError_(reg.id, String(err && err.message ? err.message : err));
    }
  });
}

function findExistingWebsiteRow_(sheet, reg, headers, headerIndex, teamColumn, emailColumn, timestampColumn) {
  const last = sheet.getLastRow();
  if (last <= headerIndex + 1) return 0;
  const values = sheet.getRange(headerIndex + 2, 1, last - headerIndex - 1, headers.length).getValues();
  const wantedEmail = String(reg.submitter_email || '').trim().toLowerCase();
  const wantedTeam = String(reg.team_name || '').trim().toLowerCase();
  const wantedTime = new Date(reg.created_at).getTime();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const emailMatches = emailColumn < 0 || String(row[emailColumn] || '').trim().toLowerCase() === wantedEmail;
    const teamMatches = String(row[teamColumn] || '').trim().toLowerCase() === wantedTeam;
    const rowTime = timestampColumn < 0 ? wantedTime : new Date(row[timestampColumn]).getTime();
    if (emailMatches && teamMatches && (timestampColumn < 0 || (Number.isFinite(rowTime) && Math.abs(rowTime - wantedTime) < 1000))) {
      return headerIndex + 2 + i;
    }
  }
  return 0;
}

function buildHeaderMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, 11).getDisplayValues()[0]
    .map(v => String(v || '').trim().toLowerCase());
  const find = predicate => headers.findIndex((h, i) => i < 11 && predicate(h));
  const columns = {
    timestamp: find(h => h === 'timestamp'),
    email: find(h => h === 'email address'),
    teamName: find(h => h.includes('team name')),
    teamTag: find(h => h.includes('team tag')),
    teamLogo: find(h => h.includes('team logo')),
    igl: find(h => h.includes('leader') && (h.includes('game') || h.includes('igl'))),
    country: find(h => h.includes('country')),
    facebook: find(h => h.includes('facebook')),
    youtube: find(h => h.includes('youtube')),
    whatsapp: find(h => h.includes('whatsapp')),
    // The existing regular form stores its rules-acceptance question in column K.
    rules: 10
  };
  const missing = Object.keys(columns).filter(k => columns[k] < 0);
  if (missing.length) {
    throw new Error('Could not identify these Form Responses 1 columns: ' + missing.join(', ') + '. No row was written.');
  }
  if (new Set(Object.values(columns)).size !== 11) {
    throw new Error('Form Responses 1 column mapping is ambiguous or duplicated. No row was written.');
  }
  if (!headers[10]) throw new Error('Expected the rules-acceptance header in column K. No row was written.');
  return columns;
}

function validateResponseHeaders_(sheet) {
  buildHeaderMap_(sheet);
}

function rowAlreadyExists_(sheet, reg, columns) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const values = sheet.getRange(2, 1, last - 1, 11).getValues();
  const wantedTime = new Date(reg.created_at).getTime();
  const wantedEmail = String(reg.submitter_email || '').trim().toLowerCase();
  const wantedTeam = String(reg.team_name || '').trim().toLowerCase();
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const time = row[columns.timestamp] instanceof Date ? row[columns.timestamp].getTime() : new Date(row[columns.timestamp]).getTime();
    if (Math.abs(time - wantedTime) < 1000 &&
        String(row[columns.email] || '').trim().toLowerCase() === wantedEmail &&
        String(row[columns.teamName] || '').trim().toLowerCase() === wantedTeam) return i + 2;
  }
  return 0;
}

function copyProofToDrive_(path, fileName) {
  if (!path) return '';
  if (/^https?:\/\//i.test(String(path))) return String(path);
  const props = PropertiesService.getScriptProperties();
  const base = props.getProperty('SUPABASE_URL').replace(/\/$/, '');
  const key = props.getProperty('SUPABASE_SERVICE_ROLE_KEY');
  const encodedPath = String(path).split('/').map(encodeURIComponent).join('/');
  const signResponse = UrlFetchApp.fetch(
    base + '/storage/v1/object/sign/' + SF_SYNC.BUCKET + '/' + encodedPath,
    {
      method: 'post',
      contentType: 'application/json',
      headers: { apikey: key, Authorization: 'Bearer ' + key },
      payload: JSON.stringify({ expiresIn: 300 }),
      muteHttpExceptions: true
    }
  );
  const signCode = signResponse.getResponseCode();
  if (signCode < 200 || signCode >= 300) throw new Error('Could not create a temporary proof link (' + signCode + ').');
  const signed = JSON.parse(signResponse.getContentText());
  const signedUrl = signed.signedURL || signed.signedUrl;
  if (!signedUrl) throw new Error('Supabase did not return a signed proof URL.');
  const fullUrl = signedUrl.startsWith('http') ? signedUrl : base + '/storage/v1' + signedUrl;
  const fileResponse = UrlFetchApp.fetch(fullUrl, { muteHttpExceptions: true });
  if (fileResponse.getResponseCode() < 200 || fileResponse.getResponseCode() >= 300) {
    throw new Error('Could not download registration proof (' + fileResponse.getResponseCode() + ').');
  }
  const blob = fileResponse.getBlob().setName(fileName + fileExtension_(blobMime_(fileResponse)));
  const file = DriveApp.createFile(blob);
  return file.getUrl();
}

function blobMime_(response) {
  const headers = response.getHeaders();
  return String(headers['Content-Type'] || headers['content-type'] || 'application/octet-stream').split(';')[0];
}

function fileExtension_(mime) {
  const map = { 'image/png': '.png', 'image/jpeg': '.jpg', 'image/webp': '.webp', 'image/gif': '.gif' };
  return map[mime] || '';
}

function supabaseRequest_(path, method, payload, prefer) {
  const props = PropertiesService.getScriptProperties();
  const base = String(props.getProperty('SUPABASE_URL') || '').replace(/\/$/, '');
  const key = props.getProperty('SUPABASE_SERVICE_ROLE_KEY');
  if (!base || !key) throw new Error('Missing Supabase Script Properties.');
  const options = {
    method: method,
    headers: { apikey: key, Authorization: 'Bearer ' + key, Prefer: prefer || 'return=minimal' },
    muteHttpExceptions: true
  };
  if (payload !== undefined) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }
  const response = UrlFetchApp.fetch(base + path, options);
  const code = response.getResponseCode();
  if (code < 200 || code >= 300) throw new Error('Supabase request failed (' + code + '): ' + response.getContentText().slice(0, 500));
  const body = response.getContentText();
  return body ? JSON.parse(body) : null;
}

function markSynced_(registrationId, rowNumber) {
  supabaseRequest_(
    '/rest/v1/arena_tournament_registrations?id=eq.' + encodeURIComponent(registrationId),
    'patch',
    { sheet_synced_at: new Date().toISOString(), sheet_sync_error: null, sheet_row_id: String(rowNumber) }
  );
}

function markSyncError_(registrationId, message) {
  const safe = String(message || 'Unknown sync error').slice(0, 1000);
  supabaseRequest_(
    '/rest/v1/arena_tournament_registrations?id=eq.' + encodeURIComponent(registrationId),
    'patch',
    { sheet_sync_error: safe }
  );
  console.error('Registration sync failed for ' + registrationId + ': ' + safe);
}


/**
 * Google Sheets → website registration sync.
 * Imports new rows and updates existing rows by stable sheet tab + row identity.
 * It reconciles sheet-backed website registrations, including deletions, after each successful sheet read.
 */
function syncSpreadsheetRegistrationsToWebsite_() {
  const tournaments = supabaseRequest_(
    '/rest/v1/arena_tournaments?status=eq.published&form_source_url=not.is.null&select=id,name,form_source_url,form_source_tab_name,form_template_key,form_schema,game_starts_at,expiry_hours&order=created_at.desc&limit=100',
    'get'
  ) || [];
  uniqueSheetLinkedTournaments_(tournaments.filter(isTournamentSheetSyncActive_)).forEach(tournament => {
    try {
      syncOneTournamentSheet_(tournament);
    } catch (error) {
      console.error('Sheet import failed for ' + tournament.name + ': ' + String(error && error.message ? error.message : error));
    }
  });
}

function isTournamentSheetSyncActive_(tournament) {
  const gameStart = new Date(tournament.game_starts_at).getTime();
  if (!Number.isFinite(gameStart)) return true;
  const expiryHours = Number(tournament.expiry_hours || 4);
  if (!Number.isFinite(expiryHours) || expiryHours < 0) return true;
  return gameStart + expiryHours * 60 * 60 * 1000 > Date.now();
}

function uniqueSheetLinkedTournaments_(tournaments) {
  const groups = new Map();
  (tournaments || []).forEach(tournament => {
    const parsed = parseSheetReference_(tournament.form_source_url);
    const tab = String(tournament.form_source_tab_name || (parsed.gid === null ? SF_SYNC.SHEET_NAME : parsed.gid));
    const key = parsed.spreadsheetId + ':' + tab;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(tournament);
  });
  const eligible = [];
  groups.forEach((items, key) => {
    if (items.length === 1) {
      eligible.push(items[0]);
      return;
    }
    console.error('Sheet sync skipped for ' + key + ': ' + items.length +
      ' published tournaments share one response tab. The MLBB Daily Sheet supports one published tournament at a time.');
  });
  return eligible;
}

function syncOneTournamentSheet_(tournament) {
  const parsed = parseSheetReference_(tournament.form_source_url);
  const spreadsheet = SpreadsheetApp.openById(parsed.spreadsheetId);
  let sheet = parsed.gid === null ? null : spreadsheet.getSheets().find(s => String(s.getSheetId()) === String(parsed.gid));
  if (!sheet && tournament.form_source_tab_name) sheet = spreadsheet.getSheetByName(tournament.form_source_tab_name);
  if (!sheet) sheet = spreadsheet.getSheetByName(SF_SYNC.SHEET_NAME) || spreadsheet.getSheets()[0];
  if (!sheet) throw new Error('No worksheet tab found in the linked spreadsheet.');

  const values = sheet.getDataRange().getDisplayValues();
  if (!values.length) throw new Error('The linked worksheet is empty or its headers were cleared. No registrations were deleted.');
  const headerIndex = values.findIndex(row => row.filter(v => String(v || '').trim()).length >= 2);
  if (headerIndex < 0) throw new Error('Could not detect a valid header row. No registrations were deleted.');
  const headers = values[headerIndex].map(v => String(v || '').trim());
  const fields = loadTournamentFields_(tournament);
  if (!fields.length) throw new Error('No registration question mapping exists for this tournament.');
  const mapped = fields.map((field, index) => ({
    field: field,
    column: resolveFieldColumn_(headers, field, index)
  })).filter(item => item.column >= 0);
  const teamField = mapped.find(item => item.field.field_key === 'team_name');
  if (!teamField) throw new Error('The linked sheet must contain a Team Name question/column.');

  const sheetKeyPrefix = String(sheet.getSheetId());
  const existing = supabaseRequest_(
    '/rest/v1/arena_tournament_registrations?tournament_id=eq.' + encodeURIComponent(tournament.id) +
    '&select=id,sheet_row_id,owner_user_id,submitter_email,team_name,created_at&limit=1000',
    'get'
  ) || [];
  const existingByRow = new Map(existing.filter(r => r.sheet_row_id).map(r => [String(r.sheet_row_id), r]));
  const existingByIdentity = new Map(existing.filter(r => r.team_name)
    .map(r => [registrationIdentity_(r.created_at, r.submitter_email, r.team_name), r]));
  const existingByContact = new Map(existing.filter(r => r.team_name)
    .map(r => [registrationContactIdentity_(r.submitter_email, r.team_name), r]));
  const exclusions = supabaseRequest_(
    '/rest/v1/arena_tournament_registration_sheet_exclusions?tournament_id=eq.' + encodeURIComponent(tournament.id) + '&select=sheet_row_id&limit=5000',
    'get'
  ) || [];
  const excludedRows = new Set(exclusions.map(item => String(item.sheet_row_id)));
  const activeSheetRowIds = new Set();
  const activeLegacyRowIds = new Set();

  // A header-only tab is a valid, deliberately cleared response sheet. In that case
  // the reconciliation below removes every old sheet-backed website registration.
  for (let rowIndex = headerIndex + 1; rowIndex < values.length; rowIndex++) {
    const row = values[rowIndex];
    if (!row.some(v => String(v || '').trim())) continue;
    const answers = {};
    mapped.forEach(item => {
      const key = String(item.field.field_key || '').trim();
      let value = String(row[item.column] || '').trim();
      if (key && item.field.field_type === 'file' && value) {
        try {
          value = copyDriveFileToSupabase_(value, tournament.id + '/' + sheetKeyPrefix + '-' + (rowIndex + 1) + '-' + key);
        } catch (fileError) {
          console.error('Could not copy uploaded file for ' + key + ': ' + String(fileError));
        }
      }
      if (key) answers[key] = value;
    });
    const teamName = String(answers.team_name || '').trim();
    if (!teamName) continue;

    const emailField = mapped.find(item => /email/i.test(item.field.field_key + ' ' + item.field.label));
    const emailColumn = findHeaderColumn_(headers, /email|e-mail/i);
    const email = String(emailField ? row[emailField.column] : (emailColumn >= 0 ? row[emailColumn] : '')).trim();
    const logo = String(answers.team_logo || answers.logo || '').trim();
    const proofPaths = {};
    mapped.forEach(item => {
      const key = String(item.field.field_key || '').trim();
      if (item.field.field_type === 'file' && key !== 'team_logo' && answers[key]) proofPaths[key] = answers[key];
    });

    const rowDate = row[0] ? new Date(row[0]) : null;
    const createdAt = rowDate && !isNaN(rowDate.getTime()) ? rowDate.toISOString() : new Date().toISOString();
    const identity = registrationIdentity_(createdAt, email, teamName);
    const sheetRowId = stableSheetRowId_(sheetKeyPrefix, identity);
    const legacySheetRowId = sheetKeyPrefix + ':' + (rowIndex + 1);
    const legacyRowNumber = String(rowIndex + 1);
    if (excludedRows.has(sheetRowId) || excludedRows.has(legacySheetRowId) || excludedRows.has(legacyRowNumber)) continue;

    activeSheetRowIds.add(sheetRowId);
    activeLegacyRowIds.add(legacySheetRowId);
    activeLegacyRowIds.add(legacyRowNumber);
    const payload = {
      tournament_id: tournament.id,
      submitter_email: email || null,
      team_name: teamName,
      team_logo_url: logo || null,
      answers: answers,
      proof_paths: proofPaths,
      sheet_row_id: sheetRowId,
      sheet_synced_at: new Date().toISOString(),
      sheet_sync_error: null,
      updated_at: new Date().toISOString(),
      created_at: createdAt
    };
    // Prefer stable content identity before the legacy row number. Row numbers shift
    // when a sheet row is deleted, so prioritizing them would attach the wrong team.
    const prior = existingByRow.get(sheetRowId) || existingByIdentity.get(identity) ||
      existingByContact.get(registrationContactIdentity_(email, teamName)) ||
      existingByRow.get(legacySheetRowId) || existingByRow.get(legacyRowNumber);
    if (prior) {
      // Preserve the account owner and admin review state for website-originated rows.
      const patch = Object.assign({}, payload);
      delete patch.tournament_id;
      supabaseRequest_('/rest/v1/arena_tournament_registrations?id=eq.' + encodeURIComponent(prior.id), 'patch', patch);
      prior.sheet_row_id = sheetRowId;
      existingByRow.set(sheetRowId, prior);
      existingByIdentity.set(identity, prior);
      existingByContact.set(registrationContactIdentity_(email, teamName), prior);
    } else {
      // owner_user_id is nullable for Google Form submissions without a website account.
      supabaseRequest_(
        '/rest/v1/arena_tournament_registrations?on_conflict=tournament_id,sheet_row_id',
        'post',
        payload,
        'resolution=merge-duplicates,return=minimal'
      );
    }
  }

  // Reconcile deletions only after a successful read and complete row pass. Stable
  // row IDs survive row insertions/deletions, so clearing one row cannot delete
  // neighboring registrations merely because their row numbers shifted.
  const stale = existing.filter(registration => {
    const id = String(registration.sheet_row_id || '');
    if (!id) return false;
    const belongsToThisSheet = id.indexOf(sheetKeyPrefix + ':') === 0 || /^\\d+$/.test(id);
    return belongsToThisSheet && !activeSheetRowIds.has(id) && !activeLegacyRowIds.has(id);
  });
  stale.forEach(registration => {
    supabaseRequest_(
      '/rest/v1/arena_tournament_registrations?id=eq.' + encodeURIComponent(registration.id),
      'delete'
    );
    console.log('Deleted website registration because its Google Sheets row was removed: ' + registration.id);
  });
}

function registrationIdentity_(createdAt, email, teamName) {
  const timestamp = new Date(createdAt).getTime();
  const second = Number.isFinite(timestamp) ? String(Math.floor(timestamp / 1000)) : '';
  const person = String(email || '').trim().toLowerCase();
  const team = String(teamName || '').trim().toLowerCase();
  return (second ? second + '|' : '') + (person || team);
}

function registrationContactIdentity_(email, teamName) {
  return String(email || '').trim().toLowerCase() + '|' + String(teamName || '').trim().toLowerCase();
}

function stableSheetRowId_(sheetId, identity) {
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(identity || ''),
    Utilities.Charset.UTF_8
  );
  return String(sheetId) + ':' + Utilities.base64EncodeWebSafe(digest).replace(/=+$/g, '');
}

function copyDriveFileToSupabase_(rawUrl, objectPath) {
  const value = String(rawUrl || '');
  if (!/drive\.google\.com/i.test(value)) return value;
  const idMatch = value.match(/\/d\/([a-zA-Z0-9_-]+)/) || value.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (!idMatch) return value;
  const file = DriveApp.getFileById(idMatch[1]);
  const blob = file.getBlob();
  const mime = blob.getContentType() || 'application/octet-stream';
  const extension = mime === 'image/png' ? '.png' : mime === 'image/jpeg' ? '.jpg' : mime === 'image/webp' ? '.webp' : '';
  const path = objectPath + extension;
  const props = PropertiesService.getScriptProperties();
  const base = String(props.getProperty('SUPABASE_URL') || '').replace(/\/$/, '');
  const key = props.getProperty('SUPABASE_SERVICE_ROLE_KEY');
  if (!base || !key) throw new Error('Missing Supabase Script Properties.');
  const encodedPath = path.split('/').map(encodeURIComponent).join('/');
  const response = UrlFetchApp.fetch(base + '/storage/v1/object/' + SF_SYNC.BUCKET + '/' + encodedPath, {
    method: 'post',
    headers: { apikey: key, Authorization: 'Bearer ' + key, 'x-upsert': 'true' },
    contentType: mime,
    payload: blob.getBytes(),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  if (code < 200 || code >= 300) throw new Error('Supabase Storage upload failed (' + code + '): ' + response.getContentText().slice(0, 300));
  return path;
}

function loadTournamentFields_(tournament) {
  const schema = Array.isArray(tournament.form_schema) ? tournament.form_schema : [];
  if (schema.length) return schema;
  return supabaseRequest_(
    '/rest/v1/arena_tournament_form_fields?template_key=eq.' + encodeURIComponent(tournament.form_template_key || '') +
    '&is_active=eq.true&select=field_key,legacy_column_key,label,field_type,required,display_order&order=display_order.asc',
    'get'
  ) || [];
}

function parseSheetReference_(raw) {
  const value = String(raw || '');
  const match = value.match(/\/spreadsheets\/d\/(?:e\/)?([^/?#]+)/);
  if (!match) throw new Error('The linked URL is not a Google Sheets spreadsheet.');
  const gidMatch = value.match(/[?&#]gid=(\d+)/);
  return { spreadsheetId: match[1], gid: gidMatch ? gidMatch[1] : null };
}

function normalizeSheetHeader_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
}

function resolveFieldColumn_(headers, field, index) {
  const legacy = String(field.legacy_column_key || '').trim();
  if (/^[A-Z]{1,3}$/i.test(legacy)) {
    let column = 0;
    legacy.toUpperCase().split('').forEach(ch => { column = column * 26 + ch.charCodeAt(0) - 64; });
    return column - 1;
  }
  const wanted = normalizeSheetHeader_(legacy || field.label || field.field_key);
  let found = headers.findIndex(h => normalizeSheetHeader_(h) === wanted);
  if (found >= 0) return found;
  const key = String(field.field_key || '');
  const aliases = {
    team_name: /teamname|squadname|^team$/,
    team_logo: /teamlogo|teamimage|^logo$/,
    team_tag: /teamtag|squadtag$/,
    igl_ingame_name: /teamleader|igl|leaderingamename/,
    country: /country/,
    whatsapp_information: /whatsapp|contactnumber/,
    facebook_proof: /facebook/,
    youtube_proof: /youtube/,
    rules_acceptance: /rules|regulations|acceptance/
  };
  if (aliases[key]) return findHeaderColumn_(headers, aliases[key]);
  return -1;
}

function findHeaderColumn_(headers, pattern) {
  return headers.findIndex(header => pattern.test(normalizeSheetHeader_(header)));
}
