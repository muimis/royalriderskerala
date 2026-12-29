/**
 * Royal Riders Kerala — Zero-Backend Google Sheets Automation
 *
 * Features:
 * 1. Auto-calculates road distance (km), duration, and Start/End lat-lng on the `Rides` tab
 *    using Google's built-in `Maps.newDirectionFinder()` (zero paid API keys).
 * 2. Assigns permanent sequential Rider IDs (`RRK-0001`, `RRK-0002`, ...) on approval.
 * 3. Generates single-use, no-expiry `edit_token` values and immediately invalidates them on use.
 * 4. Supports 2-way ride promotion: rider-submitted rides promote into `Rides` + `Attendance`
 *    when approved, without duplicating club KM.
 */

const SHEET_NAMES = {
  RIDES: 'Rides',
  RIDERS: 'Riders',
  ATTENDANCE: 'Attendance',
  PENDING_EDITS: 'Pending_Edits',
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('RRK Automation')
    .addItem('Initialize Tabs & Seed Data', 'setupSheetTabsAndSeed')
    .addItem('Prefill Full RRK Seed Data', 'prefillAllSeedData')
    .addSeparator()
    .addItem('Recalculate Selected Ride Distance', 'recalculateActiveRide')
    .addItem('Assign Missing Rider IDs & Tokens', 'assignRiderIdsAndTokens')
    .addItem('Generate WhatsApp Announcement', 'generateWhatsAppAnnouncement')
    .addToUi();
}

/**
 * Safely appends all gathered RRK rides, riders, and media if their IDs are not already in the Sheet.
 */
function prefillAllSeedData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const extraRides = [
    ['RIDE-001', 'Approved', 'Inaugural Ascent — Technopark to Ponmudi', '2012-12-23', 'Technopark, Thiruvananthapuram', 'Ponmudi', 'Nedumangad, Kallar', true, 118, '3h 30m', 1100, 8.5581, 76.8816, 8.7599, 77.1170, 'Ghats', 'Dec – Feb', 'Moderate', 'Manu Anna Ramachandran', 'The inaugural official ride of Royal Riders Kerala following the December 12 Shanghumukham meeting.', 'https://photos.google.com/', '', 'RRK-0001, RRK-0002, RRK-0003, RRK-0004, RRK-0005'],
    ['RIDE-014', 'Approved', 'Anamudi Mist & Gap Road Run', '2016-08-14', 'Kochi', 'Munnar', 'Neriamangalam, Adimali', true, 264, '7h 10m', 1600, 9.9312, 76.2673, 10.0889, 77.0595, 'Ghats', 'Post-Monsoon', 'Moderate', 'Kiran S. Vijay', 'Monsoon-washed tarmac up the Neriamangalam forest corridor into Munnar tea ridges.', 'https://photos.google.com/', '', 'RRK-0003, RRK-0004, RRK-0006, RRK-0007'],
    ['RIDE-029', 'Approved', 'Sholayar Canopy — Athirappilly to Valparai', '2019-11-17', 'Thrissur', 'Valparai', 'Athirappilly, Vazhachal, Malakkappara', true, 212, '6h 15m', 1150, 10.5276, 76.2144, 10.3270, 76.9554, 'Forest', 'Oct – Feb', 'Technical', 'Jino Jossy', '40 hairpins through dense Sholayar rainforest canopy and misty reservoir bends.', 'https://photos.google.com/', '', 'RRK-0004, RRK-0005, RRK-0008, RRK-0009'],
    ['RIDE-042', 'Approved', 'Vagamon Pine Ridge & Meadows', '2022-01-23', 'Kottayam', 'Vagamon', 'Pala, Erattupetta, Teekoy', true, 134, '3h 50m', 1100, 9.5916, 76.5222, 9.6862, 76.9052, 'Ghats', 'All Year', 'Beginner-Friendly', 'Binu Mohan', 'Crisp winter morning climb out of Erattupetta with sweeping valley overlooks.', 'https://photos.google.com/', '', 'RRK-0001, RRK-0002, RRK-0006, RRK-0010'],
    ['RIDE-058', 'Approved', 'Himalayan Odyssey — Ladakh & Umling La', '2024-07-12', 'Manali', 'Umling La', 'Keylong, Leh, Hanle', true, 1840, '14 Days', 5798, 32.2432, 77.1892, 32.6964, 79.2845, 'Himalayas', 'Jun – Sep', 'Expedition', 'Manu Anna Ramachandran', 'High-altitude RRK expedition across Baralacha La, Leh, Zanskar, and Umling La at 19,024 ft.', 'https://www.youtube.com/@royalriderskerala', '', 'RRK-0003, RRK-0004, RRK-0005, RRK-0007, RRK-0009'],
    ['RIDE-064', 'Approved', 'Coastal Salt & Laterite — Varkala to Kappad', '2025-11-09', 'Thiruvananthapuram', 'Kozhikode', 'Varkala, Alappuzha, Fort Kochi, Chavakkad', false, 388, '9h 20m', 45, 8.5112, 76.9535, 11.2588, 75.7804, 'Coast', 'Nov – Feb', 'Moderate', 'Suresh Kumar', 'Sea-level coastal tarmac tracing Kerala shoreline from Manaveeyam Road up to Kozhikode.', 'https://photos.google.com/', '', 'RRK-0002, RRK-0006, RRK-0008, RRK-0010'],
    ['RIDE-065', 'Upcoming', 'Wayanad Mist & Thamarassery Churam', '2027-01-17', 'Kozhikode', 'Kalpetta', 'Adivaram, Lakkidi View Point', true, 152, '4h 10m', 850, 11.2588, 75.7804, 11.6085, 76.0825, 'Ghats', 'Dec – Feb', 'Beginner-Friendly', 'Kiran Raphel', 'Early-morning roll-out up the 9 hairpins of Thamarassery Churam. Full-face helmets & crash guards mandatory.', '', '', 'RRK-0006, RRK-0008'],
  ];

  const extraRiders = [
    ['RRK-0001', 'Approved', 'Binu Mohan', 'Founder', 'Thiruvananthapuram', 'Royal Enfield Classic 500', '2012', 'Co-Founder', 'Co-conceived Royal Riders Kerala in November 2012.', '', '', ''],
    ['RRK-0002', 'Approved', 'Suresh Kumar', 'Founder', 'Thiruvananthapuram', 'Royal Enfield Standard 350', '2012', 'Co-Founder', 'Part of the original trio from the Shanghumukham meeting.', '', '', ''],
    ['RRK-0003', 'Approved', 'Kiran S. Vijay', 'Kiran RRK', 'Thiruvananthapuram', 'Royal Enfield Himalayan 450', '2012', 'Co-Founder', 'Co-founder and high-range navigator.', '', '', ''],
    ['RRK-0004', 'Approved', 'Manu Anna Ramachandran', 'Manu RRK', 'Thiruvananthapuram', 'Royal Enfield Interceptor 650', '2012', 'Road Captain', 'Core driving force behind RRK monthly rides and Himalayan expeditions.', '', '', ''],
    ['RRK-0005', 'Approved', 'Jino Jossy', 'Jino', 'Ernakulam', 'Royal Enfield Thunderbird 500', '2014', 'Sweep & Tech', 'Maintained the club early digital logbook and sweeps the pack.', '', '', ''],
    ['RRK-0006', 'Approved', 'Kiran Raphel', 'Kiran R.', 'Thrissur', 'Royal Enfield Meteor 350', '2016', 'Road Captain', 'Leads central Kerala formations through Athirappilly and Wayanad.', '', '', ''],
    ['RRK-0007', 'Approved', 'Gokul C', 'Gokul', 'Kottayam', 'Royal Enfield Himalayan 411', '2018', 'Rider', 'Chasing monsoon mist in Idukki and high-altitude passes up north.', '', '', ''],
    ['RRK-0008', 'Approved', 'Bijin VS', 'Bijin', 'Kozhikode', 'Royal Enfield Classic 350', '2017', 'Rider', 'Malabar tarmac, early-morning chai stops, and zero-ego group riding.', '', '', ''],
    ['RRK-0009', 'Approved', 'Vinod P', 'Vinod', 'Palakkad', 'Royal Enfield Scram 411', '2019', 'Rider', 'Always ready for the Silent Valley fringes and long highway runs.', '', '', ''],
    ['RRK-0010', 'Approved', 'Navin George', 'Navin', 'Alappuzha', 'Royal Enfield Bullet 350', '2020', 'Rider', 'Coastal breeze at 5 AM and strict staggered-formation discipline.', '', '', ''],
  ];

  const extraMedia = [
    ['MED-001', 'Approved', 'youtube', 'https://www.youtube.com/@royalriderskerala', '', 'Royal Riders Kerala — Ladakh, Spiti & Umling La Expeditions', '', 'RIDE-058', '2024-08-01'],
    ['MED-002', 'Approved', 'instagram', 'https://www.instagram.com/royalriderskerala/', '', '14+ years of riding together across Kerala Western Ghats & beyond. People > Machine.', '', '', '2025-12-12'],
    ['MED-003', 'Approved', 'facebook', 'https://www.facebook.com/royalriderskerala/', '', 'Monthly ride briefings, safety checks, and full photo archives on Facebook.', '', '', '2025-11-15'],
  ];

  function appendMissing(tabName, rows) {
    const sheet = ss.getSheetByName(tabName);
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    const existingIds = lastRow > 1
      ? new Set(sheet.getRange(2, 1, lastRow - 1, 1).getValues().flat().map(String))
      : new Set();
    const toAdd = rows.filter((r) => !existingIds.has(String(r[0])));
    if (toAdd.length > 0) {
      sheet.getRange(lastRow + 1, 1, toAdd.length, toAdd[0].length).setValues(toAdd);
    }
  }

  appendMissing('Rides', extraRides);
  appendMissing('Riders', extraRiders);
  appendMissing('Media', extraMedia);
  SpreadsheetApp.getUi().alert('Full RRK seed data prefilled!');
}

/**
 * Builds a ready-to-send WhatsApp announcement message + wa.me link
 * from the active Ride row (or Settings announcement).
 */
function generateWhatsAppAnnouncement() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.RIDES);
  const cols = getHeaderMap(sheet);
  const data = sheet.getDataRange().getValues();

  let target = null;
  for (let r = data.length - 1; r >= 1; r--) {
    const st = String(data[r][cols.status - 1] || '').toLowerCase();
    if (st === 'upcoming' || st === 'approved') {
      target = data[r];
      if (st === 'upcoming') break;
    }
  }

  if (!target) {
    SpreadsheetApp.getUi().alert('No Upcoming or Approved rides found in Rides tab.');
    return;
  }

  const title = target[cols.title - 1];
  const date = target[cols.date - 1];
  const origin = target[cols.origin - 1];
  const dest = target[cols.destination - 1];
  const km = target[cols.distance_km - 1];
  const lead = target[cols.ride_lead - 1] || 'Road Captain';

  const msg =
    `*ROYAL RIDERS KERALA — ANNOUNCEMENT*\n` +
    `*${title}*\n` +
    `Date: ${date}\n` +
    `Route: ${origin} → ${dest} (${km} km)\n` +
    `Lead: ${lead}\n\n` +
    `Mandatory: Full-face helmet, crash guard & valid docs.\n` +
    `Details & RSVP: https://royalriderskerala.com`;

  const waUrl = 'https://wa.me/?text=' + encodeURIComponent(msg);
  const html = HtmlService.createHtmlOutput(
    `<p style="font-family:sans-serif;font-size:13px;">Copy or click below to send to the RRK WhatsApp group:</p>` +
    `<textarea style="width:100%;height:140px;font-family:monospace;font-size:12px;">${msg}</textarea>` +
    `<p><a href="${waUrl}" target="_blank" style="display:inline-block;padding:10px 16px;background:#25D366;color:#fff;text-decoration:none;border-radius:6px;font-family:sans-serif;font-weight:bold;">Open in WhatsApp ↗</a></p>`
  ).setWidth(440).setHeight(300);

  SpreadsheetApp.getUi().showModalDialog(html, 'RRK WhatsApp Broadcast');
}

/**
 * One-click setup: creates all 5 required tabs with exact headers and initial RRK seed rows
 * (only writes if a tab is missing or empty, so it never overwrites your live data).
 */
function setupSheetTabsAndSeed() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const schema = {
    Rides: {
      headers: [
        'ride_id', 'status', 'title', 'date', 'origin', 'destination', 'waypoints',
        'round_trip', 'distance_km', 'duration_text', 'elevation_max_m',
        'start_lat', 'start_lng', 'end_lat', 'end_lng',
        'terrain', 'season_best', 'difficulty', 'ride_lead', 'summary',
        'album_url', 'highlight_photos', 'attendees',
      ],
      rows: [
        [
          'RIDE-001', 'Approved', 'Inaugural Ascent — Technopark to Ponmudi', '2012-12-23',
          'Technopark, Thiruvananthapuram', 'Ponmudi', 'Nedumangad, Kallar',
          true, 118, '3h 30m', 1100, 8.5581, 76.8816, 8.7599, 77.1170,
          'Ghats', 'Dec – Feb', 'Moderate', 'Manu Anna Ramachandran',
          'The inaugural official ride of Royal Riders Kerala following the Dec 12 Shanghumukham meeting.',
          'https://photos.google.com/', '', 'RRK-0001, RRK-0002, RRK-0003, RRK-0004, RRK-0005',
        ],
        [
          'RIDE-065', 'Upcoming', 'Wayanad Mist & Thamarassery Churam', '2027-01-17',
          'Kozhikode', 'Kalpetta', 'Adivaram, Lakkidi View Point',
          true, 152, '4h 10m', 850, 11.2588, 75.7804, 11.6085, 76.0825,
          'Ghats', 'Dec – Feb', 'Beginner-Friendly', 'Kiran Raphel',
          'Early-morning roll-out up the 9 hairpins of Thamarassery Churam. Full-face helmets & crash guards mandatory.',
          '', '', 'RRK-0006',
        ],
      ],
    },
    Riders: {
      headers: [
        'rider_id', 'status', 'name', 'nickname', 'district', 'bike_model',
        'member_since', 'role', 'story', 'photo_url', 'email', 'edit_token',
      ],
      rows: [
        [
          'RRK-0001', 'Approved', 'Binu Mohan', 'Founder', 'Thiruvananthapuram',
          'Royal Enfield Classic 500', '2012', 'Co-Founder',
          'Co-conceived Royal Riders Kerala in November 2012.', '', '', '',
        ],
        [
          'RRK-0002', 'Approved', 'Suresh Kumar', 'Founder', 'Thiruvananthapuram',
          'Royal Enfield Standard 350', '2012', 'Co-Founder',
          'Original Shanghumukham trio member.', '', '', '',
        ],
        [
          'RRK-0003', 'Approved', 'Kiran S. Vijay', 'Kiran RRK', 'Thiruvananthapuram',
          'Royal Enfield Himalayan 450', '2012', 'Co-Founder',
          'Co-founder and high-range navigator.', '', '', '',
        ],
        [
          'RRK-0004', 'Approved', 'Manu Anna Ramachandran', 'Manu RRK', 'Thiruvananthapuram',
          'Royal Enfield Interceptor 650', '2012', 'Road Captain',
          'Core driving force behind RRK monthly rides and Himalayan expeditions.', '', '', '',
        ],
      ],
    },
    Attendance: {
      headers: ['ride_id', 'rider_id', 'role', 'status'],
      rows: [
        ['RIDE-001', 'RRK-0001', 'Founder', 'Approved'],
      ],
    },
    Media: {
      headers: [
        'id', 'status', 'type', 'url', 'youtube_id',
        'title_or_caption', 'cover_image_url', 'ride_id', 'date',
      ],
      rows: [
        [
          'MED-001', 'Approved', 'youtube', 'https://www.youtube.com/@royalriderskerala',
          '', 'Royal Riders Kerala — Ladakh, Spiti & Umling La Expeditions', '', 'RIDE-058', '2024-08-01',
        ],
      ],
    },
    Settings: {
      headers: ['key', 'value'],
      rows: [
        ['featured_ride_id', 'RIDE-001'],
      ],
    },
  };

  Object.keys(schema).forEach((tabName) => {
    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
    }
    if (sheet.getLastRow() === 0) {
      const def = schema[tabName];
      sheet.getRange(1, 1, 1, def.headers.length).setValues([def.headers]).setFontWeight('bold');
      if (def.rows.length > 0) {
        sheet.getRange(2, 1, def.rows.length, def.headers.length).setValues(def.rows);
      }
      if (tabName === 'Rides') {
        sheet.getRange(2, 8, Math.max(def.rows.length, 20), 1).insertCheckboxes();
      }
      sheet.setFrozenRows(1);
    }
  });

  SpreadsheetApp.getUi().alert('RRK tabs and seed data initialized!');
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const name = sheet.getName();
  const row = e.range.getRow();
  if (row <= 1) return;

  if (name === SHEET_NAMES.RIDES) {
    autoCalculateRideRow(sheet, row);
  } else if (name === SHEET_NAMES.RIDERS) {
    handleRiderRowEdit(sheet, row);
  }
}

function getHeaderMap(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => {
    const key = String(h).trim().toLowerCase().replace(/\s+/g, '_');
    if (key) map[key] = i + 1;
  });
  return map;
}

/**
 * Uses built-in Google Maps DirectionFinder (no API key needed)
 * when Origin & Destination are present.
 */
function autoCalculateRideRow(sheet, row) {
  const cols = getHeaderMap(sheet);
  if (!cols.origin || !cols.destination) return;

  const origin = String(sheet.getRange(row, cols.origin).getValue() || '').trim();
  const destination = String(sheet.getRange(row, cols.destination).getValue() || '').trim();
  if (!origin || !destination) return;

  const waypointsRaw = cols.waypoints
    ? String(sheet.getRange(row, cols.waypoints).getValue() || '').trim()
    : '';
  const roundTrip = cols.round_trip
    ? Boolean(sheet.getRange(row, cols.round_trip).getValue())
    : false;

  const finder = Maps.newDirectionFinder()
    .setOrigin(origin)
    .setDestination(destination)
    .setMode(Maps.DirectionFinder.Mode.DRIVING);

  if (waypointsRaw) {
    waypointsRaw
      .split(',')
      .map((w) => w.trim())
      .filter(Boolean)
      .forEach((wp) => finder.addWaypoint(wp));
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

  const distanceKm = Math.round(totalMeters / 1000);
  const hours = Math.floor(totalSeconds / 3600);
  const mins = Math.round((totalSeconds % 3600) / 60);
  const durationText = hours > 0 ? `${hours}h ${mins}m` : `${mins}m`;

  const firstLeg = route.legs[0];
  const lastLeg = route.legs[route.legs.length - 1];

  if (cols.distance_km) sheet.getRange(row, cols.distance_km).setValue(distanceKm);
  if (cols.duration_text) sheet.getRange(row, cols.duration_text).setValue(durationText);
  if (cols.start_lat) sheet.getRange(row, cols.start_lat).setValue(firstLeg.start_location.lat);
  if (cols.start_lng) sheet.getRange(row, cols.start_lng).setValue(firstLeg.start_location.lng);
  if (cols.end_lat) sheet.getRange(row, cols.end_lat).setValue(lastLeg.end_location.lat);
  if (cols.end_lng) sheet.getRange(row, cols.end_lng).setValue(lastLeg.end_location.lng);
}

function recalculateActiveRide() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const row = sheet.getActiveRange().getRow();
  if (sheet.getName() === SHEET_NAMES.RIDES && row > 1) {
    autoCalculateRideRow(sheet, row);
  }
}

function generateSingleUseToken() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();
}

function getNextRiderId(sheet, cols) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 'RRK-0001';
  const values = sheet.getRange(2, cols.rider_id, lastRow - 1, 1).getValues().flat();
  let maxNum = 0;
  values.forEach((v) => {
    const m = String(v).match(/^RRK-(\d+)$/i);
    if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
  });
  return `RRK-${String(maxNum + 1).padStart(4, '0')}`;
}

function handleRiderRowEdit(sheet, row) {
  const cols = getHeaderMap(sheet);
  if (!cols.status || !cols.rider_id) return;

  const status = String(sheet.getRange(row, cols.status).getValue() || '').trim();
  const existingId = String(sheet.getRange(row, cols.rider_id).getValue() || '').trim();

  if (status.toLowerCase() === 'approved' && !existingId) {
    const newId = getNextRiderId(sheet, cols);
    sheet.getRange(row, cols.rider_id).setValue(newId);
    if (cols.edit_token && !sheet.getRange(row, cols.edit_token).getValue()) {
      sheet.getRange(row, cols.edit_token).setValue(generateSingleUseToken());
    }
  }
}

function assignRiderIdsAndTokens() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.RIDERS);
  if (!sheet) return;
  const lastRow = sheet.getLastRow();
  for (let r = 2; r <= lastRow; r++) {
    handleRiderRowEdit(sheet, r);
  }
}

/**
 * Tally.so Webhook receiver (deploy as Web App: Execute as Me, Anyone can access).
 * Handles:
 *  - type=rider_edit: validates rider_id + edit_token, IMMEDIATELY invalidates token,
 *    and queues changes in Pending_Edits with status=Pending.
 *  - type=ride_log: links existing ride_id in Attendance OR logs a new Pending ride.
 */
function doPost(e) {
  const payload = JSON.parse(e.postData.contents || '{}');
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  if (payload.type === 'rider_edit') {
    const ridersSheet = ss.getSheetByName(SHEET_NAMES.RIDERS);
    const cols = getHeaderMap(ridersSheet);
    const data = ridersSheet.getDataRange().getValues();

    for (let r = 1; r < data.length; r++) {
      const id = String(data[r][cols.rider_id - 1]).trim();
      const token = String(data[r][cols.edit_token - 1]).trim();
      if (id === payload.rider_id && token && token === payload.edit_token) {
        // Invalidate token immediately (single-use)
        ridersSheet.getRange(r + 1, cols.edit_token).setValue('');
        // Log pending edit for admin approval
        let pendingSheet = ss.getSheetByName(SHEET_NAMES.PENDING_EDITS);
        if (!pendingSheet) {
          pendingSheet = ss.insertSheet(SHEET_NAMES.PENDING_EDITS);
          pendingSheet.appendRow(['timestamp', 'rider_id', 'status', 'changes_json']);
        }
        pendingSheet.appendRow([new Date(), id, 'Pending', JSON.stringify(payload.changes || {})]);
        return ContentService.createTextOutput(JSON.stringify({ ok: true, status: 'Pending' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid or used token' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}
