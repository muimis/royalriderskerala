/**
 * Build-time Google Sheets -> Static JSON sync for Royal Riders Kerala.
 *
 * - Fetches public tabs (Rides, Riders, Attendance, Media, Settings) via GViz JSON or CSV.
 * - Falls back cleanly to src/data/seed.json when no Sheet env vars are set.
 * - Enforces strict privacy: NEVER outputs email, edit_token, phone, or Pending/Rejected rows.
 * - Computes 2-way Rides <-> Riders stats and club-wide telemetry dynamically.
 */

import fs from 'node:fs';
import path from 'node:path';

const ROOT = process.cwd();
const CONFIG_PATH = path.join(ROOT, 'club.config.json');
const SEED_PATH = path.join(ROOT, 'src', 'data', 'seed.json');
const OUT_PATH = path.join(ROOT, 'src', 'data', 'club-data.json');

const PRIVATE_FIELDS = new Set([
  'email',
  'edit_token',
  'phone',
  'whatsapp',
  'admin_notes',
]);

function loadJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, 'utf8'));
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    const next = text[i + 1];

    if (inQuotes) {
      if (ch === '"' && next === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cell += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(cell.trim());
      cell = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && next === '\n') i++;
      row.push(cell.trim());
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell.trim());
    if (row.some((c) => c !== '')) rows.push(row);
  }
  if (rows.length < 2) return [];

  const headers = rows[0].map((h) => h.toLowerCase().replace(/\s+/g, '_'));
  return rows.slice(1).map((cols) => {
    const obj = {};
    headers.forEach((h, idx) => {
      if (!PRIVATE_FIELDS.has(h)) {
        obj[h] = cols[idx] ?? '';
      }
    });
    return obj;
  });
}

async function fetchSheetTab(sheetId, tabName) {
  const url = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:csv&sheet=${encodeURIComponent(tabName)}`;
  const res = await fetch(url);
  if (!res.ok) {
    throw new Error(`Failed to fetch tab "${tabName}" (${res.status})`);
  }
  const csv = await res.text();
  return parseCsv(csv);
}

function sanitizeRecord(record) {
  const clean = {};
  for (const [k, v] of Object.entries(record)) {
    if (!PRIVATE_FIELDS.has(k.toLowerCase())) {
      clean[k] = v;
    }
  }
  return clean;
}

function splitList(val) {
  if (Array.isArray(val)) return val.map((s) => String(s).trim()).filter(Boolean);
  if (!val) return [];
  return String(val)
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
}

function toNum(val, fallback = 0) {
  const n = Number(val);
  return Number.isFinite(n) ? n : fallback;
}

function computeClubAge(foundingDateStr) {
  const start = new Date(foundingDateStr);
  const now = new Date();
  let years = now.getFullYear() - start.getFullYear();
  let months = now.getMonth() - start.getMonth();
  if (now.getDate() < start.getDate()) months--;
  if (months < 0) {
    years--;
    months += 12;
  }
  return {
    years,
    months,
    label: `${years}+ Years`,
    exactLabel: `${years}y ${months}m`,
    sinceYear: start.getFullYear(),
  };
}

async function main() {
  const config = loadJson(CONFIG_PATH);
  const sheetId = process.env.GOOGLE_SHEET_ID || config.googleSheetId;

  let rawData;
  if (sheetId) {
    console.log(`[sync-sheets] Syncing from Google Sheet: ${sheetId}`);
    try {
      const [rides, riders, attendance, media, settings] = await Promise.all([
        fetchSheetTab(sheetId, 'Rides'),
        fetchSheetTab(sheetId, 'Riders'),
        fetchSheetTab(sheetId, 'Attendance').catch(() => []),
        fetchSheetTab(sheetId, 'Media').catch(() => []),
        fetchSheetTab(sheetId, 'Settings').catch(() => []),
      ]);
      const hasApproved =
        rides.some((r) => ['approved', 'upcoming'].includes(String(r.status || '').toLowerCase())) ||
        riders.some((r) => String(r.status || '').toLowerCase() === 'approved');

      if (hasApproved) {
        rawData = { rides, riders, attendance, media, settings };
      } else {
        console.log('[sync-sheets] Google Sheet has 0 approved rows yet — falling back to src/data/seed.json');
        rawData = loadJson(SEED_PATH);
      }
    } catch (err) {
      console.warn('[sync-sheets] Sheet fetch failed, falling back to seed.json:', err.message);
      rawData = loadJson(SEED_PATH);
    }
  } else {
    console.log('[sync-sheets] No GOOGLE_SHEET_ID set — using src/data/seed.json');
    rawData = loadJson(SEED_PATH);
  }

  // 1. Filter to public statuses only
  const approvedRides = (rawData.rides || [])
    .filter((r) => {
      const s = String(r.status || '').toLowerCase();
      return s === 'approved' || s === 'upcoming';
    })
    .map((r) => {
      const clean = sanitizeRecord(r);
      return {
        ...clean,
        status: String(r.status).trim(),
        distance_km: toNum(r.distance_km, 0),
        elevation_max_m: toNum(r.elevation_max_m, 0),
        start_lat: toNum(r.start_lat, config.originHub.lat),
        start_lng: toNum(r.start_lng, config.originHub.lng),
        end_lat: toNum(r.end_lat, config.originHub.lat),
        end_lng: toNum(r.end_lng, config.originHub.lng),
        round_trip: String(r.round_trip).toLowerCase() === 'true' || r.round_trip === true,
        waypoints: splitList(r.waypoints),
        highlight_photos: splitList(r.highlight_photos),
        attendees: splitList(r.attendees),
      };
    });

  const approvedRiders = (rawData.riders || [])
    .filter((r) => String(r.status || '').toLowerCase() === 'approved')
    .map((r) => sanitizeRecord(r));

  const approvedMedia = (rawData.media || [])
    .filter((m) => String(m.status || '').toLowerCase() === 'approved')
    .map((m) => sanitizeRecord(m));

  // 2. Build 2-way attendance map (Rides <-> Riders)
  const riderToRides = new Map();
  const rideToRiders = new Map();

  function link(rideId, riderId) {
    if (!rideId || !riderId) return;
    if (!riderToRides.has(riderId)) riderToRides.set(riderId, new Set());
    if (!rideToRiders.has(rideId)) rideToRiders.set(rideId, new Set());
    riderToRides.get(riderId).add(rideId);
    rideToRiders.get(rideId).add(riderId);
  }

  for (const ride of approvedRides) {
    for (const riderId of ride.attendees) {
      link(ride.ride_id, riderId);
    }
  }

  for (const row of rawData.attendance || []) {
    if (String(row.status || 'approved').toLowerCase() === 'approved') {
      link(row.ride_id, row.rider_id);
    }
  }

  const rideById = new Map(approvedRides.map((r) => [r.ride_id, r]));

  const enrichedRides = approvedRides.map((ride) => {
    const linkedIds = Array.from(rideToRiders.get(ride.ride_id) || []);
    return {
      ...ride,
      attendees: linkedIds,
      rider_count: linkedIds.length,
    };
  });

  const enrichedRiders = approvedRiders.map((rider) => {
    const rideIds = Array.from(riderToRides.get(rider.rider_id) || []);
    const completedRiderKm = rideIds.reduce((sum, id) => {
      const ride = rideById.get(id);
      if (!ride || String(ride.status).toLowerCase() !== 'approved') return sum;
      return sum + (ride.distance_km || 0);
    }, 0);
    return {
      ...rider,
      attended_ride_ids: rideIds,
      rides_attended: rideIds.length,
      total_km: completedRiderKm,
    };
  });

  // 3. Dynamic club-wide metrics (never hardcoded)
  const completedRides = enrichedRides.filter(
    (r) => String(r.status).toLowerCase() === 'approved'
  );
  const upcomingRides = enrichedRides.filter(
    (r) => String(r.status).toLowerCase() === 'upcoming'
  );

  const uniquePlaces = new Set();
  for (const ride of completedRides) {
    if (ride.destination) uniquePlaces.add(ride.destination.toLowerCase());
    for (const wp of ride.waypoints) {
      uniquePlaces.add(wp.toLowerCase());
    }
  }

  const totalClubKm = completedRides.reduce((sum, r) => sum + (r.distance_km || 0), 0);
  const clubAge = computeClubAge(config.foundingDate);

  const output = {
    generatedAt: new Date().toISOString(),
    config,
    stats: {
      clubAge,
      totalClubKm,
      totalRides: completedRides.length,
      upcomingRidesCount: upcomingRides.length,
      uniquePlaces: uniquePlaces.size,
      approvedRidersCount: enrichedRiders.length,
    },
    rides: enrichedRides,
    riders: enrichedRiders,
    media: approvedMedia,
    settings: Object.fromEntries(
      (rawData.settings || []).map((s) => [s.key, s.value])
    ),
  };

  fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
  fs.writeFileSync(OUT_PATH, JSON.stringify(output, null, 2), 'utf8');
  console.log(
    `[sync-sheets] Wrote ${OUT_PATH} (${completedRides.length} rides, ${enrichedRiders.length} riders, ${totalClubKm} km)`
  );
}

main().catch((err) => {
  console.error('[sync-sheets] Error:', err);
  process.exit(1);
});
