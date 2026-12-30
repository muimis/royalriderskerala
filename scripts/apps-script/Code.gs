/**
 * Royal Riders Kerala — Google Apps Script
 *
 * Tabs:
 *   - `Submissions`    (Tally 8-field intake, default Pending)
 *   - `Master_Riders`  (Sanitized public mirror — NEVER includes email, blood_group, phone, edit_token)
 *   - `Corrections`    (Single-use edit requests routed as Pending)
 *   - `Master_Routes`  (Admin Ride Log with Maps.newDirectionFinder() auto-km & coordinates)
 */

const TABS = {
  ROUTES: 'Master_Routes',
  SUBMISSIONS: 'Submissions',
  MASTER_RIDERS: 'Master_Riders',
  CORRECTIONS: 'Corrections',
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('RRK Automation')
    .addItem('1. Add Admin Columns to Submissions', 'ensureAdminColumnsOnSubmissions')
    .addItem('2. Enable Auto-Triggers (Email, Maps & 6h Publish)', 'installTriggers')
    .addSeparator()
    .addItem('Approve Selected Riders & Sync Master_Riders', 'processAllApprovals')
    .addItem('Recalculate Selected Route KM', 'recalculateSelectedRoute')
    .addItem('Publish Website Now', 'triggerSiteRebuild')
    .addToUi();
}

function triggerSiteRebuild() {
  const props = PropertiesService.getScriptProperties();
  let hookUrl = props.getProperty('CF_DEPLOY_HOOK') || '';

  if (!hookUrl.startsWith('https://api.cloudflare.com/')) {
    props.deleteProperty('CF_DEPLOY_HOOK');
    const ui = SpreadsheetApp.getUi();
    const res = ui.prompt(
      'Cloudflare Deploy Hook',
      'Paste the full URL from Cloudflare (https://api.cloudflare.com/client/v4/pages/webhooks/deploy_hooks/...):',
      ui.ButtonSet.OK_CANCEL
    );
    if (res.getSelectedButton() !== ui.Button.OK) return;
    hookUrl = res.getResponseText().trim();
    if (!hookUrl.startsWith('https://api.cloudflare.com/')) {
      ui.alert('Invalid URL. Must start with https://api.cloudflare.com/');
      return;
    }
    props.setProperty('CF_DEPLOY_HOOK', hookUrl);
  }

  UrlFetchApp.fetch(hookUrl, { method: 'post' });
  SpreadsheetApp.getUi().alert('Rebuild triggered! Your live site will update in ~30 seconds.');
}

function installTriggers() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach((t) => {
    const fn = t.getHandlerFunction();
    if (fn === 'handleInstallableEdit' || fn === 'autoPublishIfConfigured') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('handleInstallableEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('autoPublishIfConfigured').timeBased().everyHours(6).create();
  SpreadsheetApp.getUi().alert('Auto-triggers enabled!');
}

function autoPublishIfConfigured() {
  const hookUrl = PropertiesService.getScriptProperties().getProperty('CF_DEPLOY_HOOK') || '';
  if (hookUrl.startsWith('https://api.cloudflare.com/')) {
    UrlFetchApp.fetch(hookUrl, { method: 'post' });
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (row <= 1) return;
  if (sheet.getName() === TABS.SUBMISSIONS) {
    handleSubmissionApproval(sheet, row, false);
  }
}

function handleInstallableEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (row <= 1) return;

  if (sheet.getName() === TABS.ROUTES) {
    calculateRouteRow(sheet, row);
  } else if (sheet.getName() === TABS.SUBMISSIONS) {
    handleSubmissionApproval(sheet, row, true);
  }
}

function getHeaderMap(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => {
    const key = String(h).trim().toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '');
    if (key) map[key] = i + 1;
  });
  return map;
}

/**
 * Strictly calculates Origin -> Destination (+ optional Waypoints & Round Trip)
 * on Master_Routes using Google's built-in Maps.newDirectionFinder().
 */
function calculateRouteRow(sheet, row) {
  const cols = getHeaderMap(sheet);
  if (!cols.origin || !cols.destination) return;

  const origin = String(sheet.getRange(row, cols.origin).getValue() || '').trim();
  const destination = String(sheet.getRange(row, cols.destination).getValue() || '').trim();
  if (!origin || !destination) return;

  const waypointsRaw = cols.waypoints ? String(sheet.getRange(row, cols.waypoints).getValue() || '').trim() : '';
  const roundTrip = cols.round_trip ? Boolean(sheet.getRange(row, cols.round_trip).getValue()) : false;

  const finder = Maps.newDirectionFinder()
    .setOrigin(origin)
    .setDestination(destination)
    .setMode(Maps.DirectionFinder.Mode.DRIVING);

  if (waypointsRaw) {
    waypointsRaw.split(',').map((w) => w.trim()).filter(Boolean).forEach((wp) => finder.addWaypoint(wp));
  }

  const directions = finder.getDirections();
  if (!directions.routes || directions.routes.length === 0) return;

  const route = directions.routes[0];
  let totalMeters = 0;
  let totalSeconds = 0;
  route.legs.forEach((leg) => {
    totalMeters += leg.distance.value;
    totalSeconds += leg.duration.value;
  });

  if (roundTrip) {
    totalMeters *= 2;
    totalSeconds *= 2;
  }

  const km = Math.round(totalMeters / 1000);
  const hours = Math.floor(totalSeconds / 3600);
  const mins = Math.round((totalSeconds % 3600) / 60);
  const durationText = hours > 0 ? `${hours}h ${mins}m` : `${mins}m`;

  const firstLeg = route.legs[0];
  const lastLeg = route.legs[route.legs.length - 1];

  if (cols.distance_km) sheet.getRange(row, cols.distance_km).setValue(km);
  if (cols.duration) sheet.getRange(row, cols.duration).setValue(durationText);
  if (cols.start_lat) sheet.getRange(row, cols.start_lat).setValue(firstLeg.start_location.lat);
  if (cols.start_lng) sheet.getRange(row, cols.start_lng).setValue(firstLeg.start_location.lng);
  if (cols.end_lat) sheet.getRange(row, cols.end_lat).setValue(lastLeg.end_location.lat);
  if (cols.end_lng) sheet.getRange(row, cols.end_lng).setValue(lastLeg.end_location.lng);
}

function recalculateSelectedRoute() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const row = sheet.getActiveRange().getRow();
  if (sheet.getName() === TABS.ROUTES && row > 1) {
    calculateRouteRow(sheet, row);
  }
}

function generateToken() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();
}

function getNextRiderId(sheet, cols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 'RRK-0001';
  const ids = sheet.getRange(2, cols.rider_id, lastRow - 1, 1).getValues().flat();
  let maxNum = 0;
  ids.forEach((v) => {
    const m = String(v).match(/^RRK-(\d+)$/i);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  });
  return `RRK-${String(maxNum + 1).padStart(4, '0')}`;
}

function handleSubmissionApproval(sheet, row, allowExternalServices) {
  const cols = getHeaderMap(sheet);
  if (!cols.status || !cols.rider_id) return;

  const status = String(sheet.getRange(row, cols.status).getValue() || '').trim();
  if (status.toLowerCase() !== 'approved') return;

  let riderId = String(sheet.getRange(row, cols.rider_id).getValue() || '').trim();
  const email = cols.email ? String(sheet.getRange(row, cols.email).getValue() || '').trim().toLowerCase() : '';

  if (!riderId && email) {
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < data.length; r++) {
      if (r + 1 === row) continue;
      const rowEmail = String(data[r][cols.email - 1] || '').trim().toLowerCase();
      const rowId = String(data[r][cols.rider_id - 1] || '').trim();
      if (rowEmail === email && rowId) {
        riderId = rowId;
        break;
      }
    }
  }

  if (!riderId) {
    riderId = getNextRiderId(sheet, cols);
  }
  sheet.getRange(row, cols.rider_id).setValue(riderId);

  let token = cols.edit_token ? String(sheet.getRange(row, cols.edit_token).getValue() || '').trim() : '';
  if (cols.edit_token && !token) {
    token = generateToken();
    sheet.getRange(row, cols.edit_token).setValue(token);

    if (allowExternalServices && email) {
      const name = cols.full_name_road_alias ? sheet.getRange(row, cols.full_name_road_alias).getValue() : 'Rider';
      const editUrl = `https://tally.so/r/0VLxEA?rider_id=${encodeURIComponent(riderId)}&edit_token=${encodeURIComponent(token)}`;
      MailApp.sendEmail({
        to: email,
        subject: `Royal Riders Kerala — Permanent Rider ID: ${riderId}`,
        body:
          `Hi ${name},\n\n` +
          `Your Royal Riders Kerala profile is approved!\n` +
          `Permanent Rider ID: ${riderId}\n\n` +
          `Single-use edit link (no expiry — invalidated immediately once used):\n` +
          `${editUrl}\n\n` +
          `To ride for fun,\nRoyal Riders Kerala`,
      });
    }
  }

  syncSanitizedMasterRiders();
}

/**
 * Mirrors ONLY sanitized public columns of Approved riders into `Master_Riders`.
 * Never copies email, blood_group, phone, or edit_token.
 */
function syncSanitizedMasterRiders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subs = ss.getSheetByName(TABS.SUBMISSIONS);
  if (!subs) return;

  const cols = getHeaderMap(subs);
  const data = subs.getDataRange().getValues();
  const publicHeaders = ['Rider ID', 'Status', 'Full Name / Road Alias', 'City / Starting Chapter', 'First Ride Year', 'Rides Attended', 'Machine(s) You Ride', 'Best 1 Photo', 'One-Line Memory'];
  const publicRows = [];

  for (let r = 1; r < data.length; r++) {
    const status = String(data[r][cols.status - 1] || '').trim();
    const riderId = String(data[r][cols.rider_id - 1] || '').trim();
    if (status.toLowerCase() === 'approved' && riderId) {
      publicRows.push([
        riderId,
        'Approved',
        cols.full_name_road_alias ? data[r][cols.full_name_road_alias - 1] : '',
        cols.city_starting_chapter ? data[r][cols.city_starting_chapter - 1] : '',
        cols.first_ride_year ? data[r][cols.first_ride_year - 1] : '',
        cols.rides_attended ? data[r][cols.rides_attended - 1] : '',
        cols.machine_s_you_ride ? data[r][cols.machine_s_you_ride - 1] : '',
        cols.best_1_photo ? data[r][cols.best_1_photo - 1] : '',
        cols.one_line_memory ? data[r][cols.one_line_memory - 1] : '',
      ]);
    }
  }

  let master = ss.getSheetByName(TABS.MASTER_RIDERS) || ss.insertSheet(TABS.MASTER_RIDERS);
  master.clear();
  master.getRange(1, 1, 1, publicHeaders.length).setValues([publicHeaders]).setFontWeight('bold');
  if (publicRows.length > 0) {
    master.getRange(2, 1, publicRows.length, publicHeaders.length).setValues(publicRows);
  }
  master.setFrozenRows(1);
}

function processAllApprovals() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.SUBMISSIONS);
  if (!sheet) return;
  for (let r = 2; r <= sheet.getLastRow(); r++) {
    handleSubmissionApproval(sheet, r, true);
  }
}

/**
 * Single-use edit webhook: validates rider_id + edit_token, immediately invalidates token,
 * and logs correction into `Corrections` tab as `Pending`.
 */
function doPost(e) {
  const payload = JSON.parse(e.postData.contents || '{}');
  if (payload.type !== 'rider_edit') {
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const subs = ss.getSheetByName(TABS.SUBMISSIONS);
  const cols = getHeaderMap(subs);
  const data = subs.getDataRange().getValues();

  for (let r = 1; r < data.length; r++) {
    const id = String(data[r][cols.rider_id - 1] || '').trim();
    const token = String(data[r][cols.edit_token - 1] || '').trim();
    if (id === payload.rider_id && token && token === payload.edit_token) {
      subs.getRange(r + 1, cols.edit_token).setValue('');
      let corr = ss.getSheetByName(TABS.CORRECTIONS);
      if (!corr) {
        corr = ss.insertSheet(TABS.CORRECTIONS);
        corr.appendRow(['Timestamp', 'Rider ID', 'Status', 'Changes JSON']);
      }
      corr.appendRow([new Date(), id, 'Pending', JSON.stringify(payload)]);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, status: 'Pending' })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid or already used token' })).setMimeType(ContentService.MimeType.JSON);
}

function ensureAdminColumnsOnSubmissions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABS.SUBMISSIONS);
  if (!sheet) return;
  const cols = getHeaderMap(sheet);
  ['Status', 'Rider ID', 'edit_token'].forEach((name) => {
    const key = name.toLowerCase().replace(/[^a-z0-9]+/g, '_');
    if (!cols[key]) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(name).setFontWeight('bold');
    }
  });
  SpreadsheetApp.getUi().alert('Admin columns ready on Submissions!');
}
