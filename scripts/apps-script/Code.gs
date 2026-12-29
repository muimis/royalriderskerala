/**
 * Royal Riders Kerala — Google Apps Script (`Master_Routes` + `Submissions`)
 *
 * 1. `Submissions` tab (8-field Tally Rider Form):
 *    - Deduplicates by Email / Rider ID.
 *    - On approval (`status = Approved`), assigns permanent `RRK-XXXX` ID,
 *      generates a single-use `edit_token` (no expiry timer), and emails the rider.
 *    - On single-use edit (`doPost`), immediately invalidates `edit_token` and
 *      routes the update back to `Pending` for admin review.
 * 2. `Master_Routes` tab (Admin Ride Log):
 *    - Uses `Maps.newDirectionFinder()` to auto-calculate `Distance KM`, `Duration`,
 *      and `Start/End` lat-lng coordinates when Origin & Destination are entered.
 *    - `album_url` is optional and blank-safe.
 */

const TABS = {
  ROUTES: 'Master_Routes',
  SUBMISSIONS: 'Submissions',
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('RRK Automation')
    .addItem('1. Add Admin Columns to Submissions', 'ensureAdminColumnsOnSubmissions')
    .addItem('2. Enable Auto-Triggers (Email & Maps)', 'installTriggers')
    .addSeparator()
    .addItem('Approve Selected Riders & Send IDs', 'processAllApprovals')
    .addItem('Recalculate Selected Route KM', 'recalculateSelectedRoute')
    .addItem('Publish Website Now', 'triggerSiteRebuild')
    .addToUi();
}

/**
 * Triggers an immediate Cloudflare Pages rebuild from Google Sheets.
 * Prompts once for your Cloudflare Deploy Hook URL and saves it in Script Properties.
 */
function triggerSiteRebuild() {
  const props = PropertiesService.getScriptProperties();
  let hookUrl = props.getProperty('CF_DEPLOY_HOOK') || '';

  if (!hookUrl.startsWith('https://api.cloudflare.com/')) {
    props.deleteProperty('CF_DEPLOY_HOOK');
    const ui = SpreadsheetApp.getUi();
    const res = ui.prompt(
      'Cloudflare Deploy Hook',
      'Paste the full URL from Cloudflare (starts with https://api.cloudflare.com/client/v4/pages/webhooks/deploy_hooks/...):',
      ui.ButtonSet.OK_CANCEL
    );
    if (res.getSelectedButton() !== ui.Button.OK) return;
    hookUrl = res.getResponseText().trim();
    if (!hookUrl.startsWith('https://api.cloudflare.com/')) {
      ui.alert('Invalid URL. Copy the full https://api.cloudflare.com/... Deploy Hook URL from Cloudflare Pages → Settings → Builds & deployments → Deploy hooks.');
      return;
    }
    props.setProperty('CF_DEPLOY_HOOK', hookUrl);
  }

  UrlFetchApp.fetch(hookUrl, { method: 'post' });
  SpreadsheetApp.getUi().alert('Rebuild triggered! Your live site will update in ~30 seconds.');
}

/**
 * Installs an authorized onEdit trigger so Maps, DriveApp, and MailApp
 * run automatically whenever a row is edited.
 */
function installTriggers() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach((t) => {
    const fn = t.getHandlerFunction();
    if (fn === 'handleInstallableEdit' || fn === 'autoPublishIfConfigured') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('handleInstallableEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
  ScriptApp.newTrigger('autoPublishIfConfigured')
    .timeBased()
    .everyHours(6)
    .create();
  SpreadsheetApp.getUi().alert('Auto-triggers enabled! Maps, Drive photo archive, Email, and 6-hour auto-publish are active.');
}

function autoPublishIfConfigured() {
  const hookUrl = PropertiesService.getScriptProperties().getProperty('CF_DEPLOY_HOOK');
  if (hookUrl) {
    UrlFetchApp.fetch(hookUrl, { method: 'post' });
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

/**
 * Safely appends Admin-only columns (`Status`, `Rider ID`, `edit_token`)
 * to the right of Tally's columns in `Submissions` without disturbing Tally's headers.
 */
function ensureAdminColumnsOnSubmissions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(TABS.SUBMISSIONS);
  if (!sheet) return;
  const cols = getHeaderMap(sheet);
  const needed = ['Status', 'Rider ID', 'edit_token'];
  needed.forEach((name) => {
    const key = name.toLowerCase().replace(/[^a-z0-9]+/g, '_');
    if (!cols[key]) {
      const nextCol = sheet.getLastColumn() + 1;
      sheet.getRange(1, nextCol).setValue(name).setFontWeight('bold');
    }
  });
  SpreadsheetApp.getUi().alert('Admin columns (Status, Rider ID, edit_token) are ready on Submissions!');
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  if (row <= 1) return;

  // Simple onEdit only runs permission-free ID assignment;
  // installable trigger (handleInstallableEdit) handles Maps, DriveApp & MailApp.
  if (sheet.getName() === TABS.SUBMISSIONS) {
    handleSubmissionApproval(sheet, row, false);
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
 * Auto-calculates Distance KM, Duration, and Start/End Lat-Lng using built-in Maps.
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

function archivePhotoToDrive(photoUrl, riderId) {
  try {
    const folderName = 'RRK_Rider_Photos';
    const folders = DriveApp.getFoldersByName(folderName);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    const blob = UrlFetchApp.fetch(photoUrl).getBlob();
    const file = folder.createFile(blob).setName(`${riderId}.jpg`);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return `https://lh3.googleusercontent.com/d/${file.getId()}`;
  } catch (err) {
    return '';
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

/**
 * Assigns permanent RRK-XXXX ID + single-use edit_token (no expiry) on approval,
 * deduplicates by email, and emails the rider their ID + edit link.
 */
function handleSubmissionApproval(sheet, row, allowExternalServices) {
  const cols = getHeaderMap(sheet);
  if (!cols.status || !cols.rider_id) return;

  const status = String(sheet.getRange(row, cols.status).getValue() || '').trim();
  if (status.toLowerCase() !== 'approved') return;

  let riderId = String(sheet.getRange(row, cols.rider_id).getValue() || '').trim();
  const email = cols.email ? String(sheet.getRange(row, cols.email).getValue() || '').trim().toLowerCase() : '';

  // Deduplicate by email if already assigned an RRK-XXXX ID
  if (!riderId && email) {
    const lastRow = sheet.getLastRow();
    const data = sheet.getDataRange().getValues();
    for (let r = 1; r < lastRow; r++) {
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

  if (allowExternalServices && cols.best_1_photo) {
    const photoUrl = String(sheet.getRange(row, cols.best_1_photo).getValue() || '').trim();
    if (photoUrl && photoUrl.indexOf('tally.so') !== -1) {
      const driveUrl = archivePhotoToDrive(photoUrl, riderId);
      if (driveUrl) sheet.getRange(row, cols.best_1_photo).setValue(driveUrl);
    }
  }

  let token = cols.edit_token ? String(sheet.getRange(row, cols.edit_token).getValue() || '').trim() : '';
  if (cols.edit_token && !token) {
    token = generateToken();
    sheet.getRange(row, cols.edit_token).setValue(token);

    if (allowExternalServices && email) {
      const name = cols.full_name_road_alias ? sheet.getRange(row, cols.full_name_road_alias).getValue() : 'Rider';
      const editUrl = `https://tally.so/r/0VLxEA?rider_id=${encodeURIComponent(riderId)}&edit_token=${encodeURIComponent(token)}`;
      MailApp.sendEmail({
        to: email,
        subject: `Welcome to Royal Riders Kerala — Your Rider ID: ${riderId}`,
        body:
          `Hi ${name},\n\n` +
          `Your Royal Riders Kerala profile is approved!\n` +
          `Permanent Rider ID: ${riderId}\n\n` +
          `If you ever need to update your bike, photo, or memory, use this single-use edit link (no expiry):\n` +
          `${editUrl}\n\n` +
          `Once used, the link is invalidated immediately and your update goes to admin review.\n\n` +
          `To ride for fun,\nRoyal Riders Kerala`,
      });
    }
  }
}

function processAllApprovals() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.SUBMISSIONS);
  if (!sheet) return;
  for (let r = 2; r <= sheet.getLastRow(); r++) {
    handleSubmissionApproval(sheet, r, true);
  }
}

/**
 * Webhook for single-use edit submissions (`type=rider_edit`).
 * Immediately invalidates `edit_token` and marks row `Pending` for admin review.
 */
function doPost(e) {
  const payload = JSON.parse(e.postData.contents || '{}');
  if (payload.type !== 'rider_edit') {
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS.SUBMISSIONS);
  const cols = getHeaderMap(sheet);
  const data = sheet.getDataRange().getValues();

  for (let r = 1; r < data.length; r++) {
    const id = String(data[r][cols.rider_id - 1] || '').trim();
    const token = String(data[r][cols.edit_token - 1] || '').trim();
    if (id === payload.rider_id && token && token === payload.edit_token) {
      // Immediately invalidate single-use token and reset status to Pending
      sheet.getRange(r + 1, cols.edit_token).setValue('');
      sheet.getRange(r + 1, cols.status).setValue('Pending');
      if (payload.bike && cols.machine_s_you_ride) sheet.getRange(r + 1, cols.machine_s_you_ride).setValue(payload.bike);
      if (payload.city && cols.city_starting_chapter) sheet.getRange(r + 1, cols.city_starting_chapter).setValue(payload.city);
      if (payload.memory && cols.one_line_memory) sheet.getRange(r + 1, cols.one_line_memory).setValue(payload.memory);
      if (payload.photo && cols.best_1_photo) sheet.getRange(r + 1, cols.best_1_photo).setValue(payload.photo);
      return ContentService.createTextOutput(JSON.stringify({ ok: true, status: 'Pending' })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid or already used token' })).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Creates `Master_Routes` and `Submissions` tabs with exact column headers for Tally.
 */
function setupMasterAndSubmissions() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const routeHeaders = [
    'Ride ID', 'Status', 'Ride Name', 'Date', 'Origin', 'Destination',
    'Waypoints', 'Round Trip', 'Distance KM', 'Duration',
    'Start Lat', 'Start Lng', 'End Lat', 'End Lng',
    'Terrain', 'Notes', 'album_url', 'youtube_url',
  ];
  let routes = ss.getSheetByName(TABS.ROUTES) || ss.insertSheet(TABS.ROUTES);
  if (routes.getLastRow() === 0) {
    routes.getRange(1, 1, 1, routeHeaders.length).setValues([routeHeaders]).setFontWeight('bold');
    routes.getRange(2, 1, 1, routeHeaders.length).setValues([
      ['RIDE-001', 'Approved', 'Inaugural Ascent — Technopark to Ponmudi', '2012-12-23', 'Technopark, Thiruvananthapuram', 'Ponmudi', 'Nedumangad, Kallar', true, 118, '3h 30m', 8.5581, 76.8816, 8.7599, 77.1170, 'Ghats', 'Inaugural club ride.', '', ''],
    ]);
    routes.getRange(2, 8, 1, 1).insertCheckboxes();
    routes.setFrozenRows(1);
  }

  const subHeaders = [
    'Full Name / Road Alias', 'City / Starting Chapter', 'First Ride Year',
    'Rides Attended', 'Other / Not listed', 'Machine(s) You Ride',
    'Best 1 Photo', 'One-Line Memory', 'Blood Group', 'Phone Number',
    'Email', 'Public Display Consent', 'Status', 'Rider ID', 'edit_token',
  ];
  let subs = ss.getSheetByName(TABS.SUBMISSIONS) || ss.insertSheet(TABS.SUBMISSIONS);
  if (subs.getLastRow() === 0) {
    subs.getRange(1, 1, 1, subHeaders.length).setValues([subHeaders]).setFontWeight('bold');
    subs.getRange(2, 1, 1, subHeaders.length).setValues([
      ['Binu Mohan', 'Thiruvananthapuram', '2012', 'RIDE-001', '', 'Royal Enfield Classic 500', '', 'Co-conceived RRK in Nov 2012.', '', '', '', true, 'Approved', 'RRK-0001', ''],
    ]);
    subs.getRange(2, 12, 1, 1).insertCheckboxes();
    subs.setFrozenRows(1);
  }

  SpreadsheetApp.getUi().alert('Master_Routes & Submissions tabs initialized!');
}
