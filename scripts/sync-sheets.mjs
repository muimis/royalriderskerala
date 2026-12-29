/**
 * Build-time Google Sheets -> Static JSON sync for Royal Riders Kerala.
 *
 * Fetches:
 *   - `Master_Routes` (Club rides; Approved + Upcoming)
 *   - `Submissions`   (Rider profiles; Approved + Public Display Consent = TRUE)
 *   - `Partners`      (Optional; hidden automatically when empty or missing)
 *
 * Strictly strips `email`, `edit_token`, `phone`, and any `Pending` rows.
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
  'phone_number',
  'emergency_contact',
  'blood_group',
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

  const headers = rows[0].map((h) =>
    h
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_|_$/g, '')
  );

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
  if (!res.ok) throw new Error(`Failed to fetch tab "${tabName}" (${res.status})`);
  return parseCsv(await res.text());
}

function isTrue(val) {
  const s = String(val || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1' || s === 'checked';
}

function toNum(val, fallback = 0) {
  const n = Number(String(val || '').replace(/[^0-9.-]/g, ''));
  return Number.isFinite(n) ? n : fallback;
}

function splitList(val) {
  if (Array.isArray(val)) return val.map((s) => String(s).trim()).filter(Boolean);
  if (!val) return [];
  return String(val)
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
}

function extractYouTubeId(url) {
  if (!url) return '';
  const m = String(url).match(
    /(?:youtube\.com\/(?:watch\?v=|shorts\/|embed\/)|youtu\.be\/)([a-zA-Z0-9_-]{11})/
  );
  return m ? m[1] : '';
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

function normalizeRoute(r, idx, config) {
  const rideId = r.ride_id || `RIDE-${String(idx + 1).padStart(3, '0')}`;
  const origin = r.origin || 'Thiruvananthapuram';
  const destination = r.destination || '';
  const albumUrl = String(r.album_url || '').trim();
  const ytUrl = String(r.youtube_url || '').trim();
  const ytId = extractYouTubeId(ytUrl || albumUrl);

  return {
    ride_id: rideId,
    status: String(r.status || 'Approved').trim(),
    title: r.ride_name || r.title || `${origin} → ${destination}`,
    date: r.date || '',
    origin,
    destination,
    waypoints: splitList(r.waypoints),
    round_trip: isTrue(r.round_trip),
    distance_km: toNum(r.distance_km, 0),
    duration_text: r.duration || r.duration_text || '',
    elevation_max_m: toNum(r.elevation_max_m, 0),
    start_lat: toNum(r.start_lat, config.originHub.lat),
    start_lng: toNum(r.start_lng, config.originHub.lng),
    end_lat: toNum(r.end_lat, config.originHub.lat),
    end_lng: toNum(r.end_lng, config.originHub.lng),
    terrain: r.terrain || (toNum(r.start_lat, 8.5) > 20 ? 'Himalayas' : 'Ghats'),
    season_best: r.season_best || 'All Year',
    difficulty: r.difficulty || 'Moderate',
    ride_lead: r.ride_lead || '',
    summary: r.notes || r.summary || '',
    album_url: albumUrl,
    youtube_id: ytId,
    youtube_url: ytUrl,
    attendees: [],
    rider_count: 0,
  };
}

function normalizeSubmission(s) {
  const attended = [
    ...splitList(s.rides_attended),
    ...splitList(s.other_not_listed),
  ];
  const consentVal =
    s.public_display_consent ??
    s.public_display_consent_i_consent_to_my_details_being_displayed_publicly;

  return {
    rider_id: s.rider_id || '',
    status: 'Approved',
    consent_ok: consentVal === undefined ? true : isTrue(consentVal),
    name: s.full_name_road_alias || s.name || 'Rider',
    district: s.city_starting_chapter || s.district || 'Kerala',
    member_since: s.first_ride_year || s.member_since || '2012',
    bike_model: s.machine_s_you_ride || s.bike_model || 'Royal Enfield',
    photo_url: s.best_1_photo || s.photo_url || '',
    story: s.one_line_memory || s.story || '',
    role: s.role || 'Rider',
    attended_raw: attended,
    attended_ride_ids: [],
    rides_attended: 0,
    total_km: 0,
  };
}

async function main() {
  const config = loadJson(CONFIG_PATH);
  const sheetId = process.env.GOOGLE_SHEET_ID || config.googleSheetId;

  let rides = [];
  let riders = [];
  let partners = [];
  let usedSeed = false;

  if (sheetId) {
    console.log(`[sync-sheets] Syncing Master_Routes & Submissions from Sheet: ${sheetId}`);
    try {
      const [rawRoutes, rawSubs, rawPartners] = await Promise.all([
        fetchSheetTab(sheetId, 'Master_Routes'),
        fetchSheetTab(sheetId, 'Submissions'),
        fetchSheetTab(sheetId, 'Partners').catch(() => []),
      ]);

      rides = rawRoutes
        .filter((r) => ['approved', 'upcoming'].includes(String(r.status || '').toLowerCase()))
        .map((r, i) => normalizeRoute(r, i, config));

      riders = rawSubs
        .filter((s) => String(s.status || '').toLowerCase() === 'approved')
        .map((s) => normalizeSubmission(s))
        .filter((s) => s.consent_ok);

      partners = rawPartners.filter(
        (p) => String(p.status || 'approved').toLowerCase() === 'approved'
      );
    } catch (err) {
      console.warn('[sync-sheets] Sheet tabs not ready yet, falling back to seed.json:', err.message);
    }
  }

  if (rides.length === 0 && riders.length === 0) {
    console.log('[sync-sheets] Using src/data/seed.json');
    const seed = loadJson(SEED_PATH);
    rides = (seed.master_routes || seed.rides || [])
      .filter((r) => ['approved', 'upcoming'].includes(String(r.status || '').toLowerCase()))
      .map((r, i) => normalizeRoute(r, i, config));

    riders = (seed.submissions || seed.riders || [])
      .filter((s) => String(s.status || '').toLowerCase() === 'approved')
      .map((s) => normalizeSubmission(s));

    partners = (seed.partners || []).filter(
      (p) => String(p.status || '').toLowerCase() === 'approved'
    );
    usedSeed = true;
  }

  // Link Riders <-> Master_Routes (matches "14", "RIDE-014", or ride name/destination)
  const rideAttendees = new Map(rides.map((r) => [r.ride_id, new Set()]));
  for (const rider of riders) {
    const matchedIds = new Set();
    for (const token of rider.attended_raw) {
      const lower = token.toLowerCase();
      const numMatch = lower.match(/^(\d+)$/);
      const paddedId = numMatch ? `ride-${numMatch[1].padStart(3, '0')}` : '';
      for (const ride of rides) {
        if (
          ride.ride_id.toLowerCase() === lower ||
          (paddedId && ride.ride_id.toLowerCase() === paddedId) ||
          ride.title.toLowerCase().includes(lower) ||
          ride.destination.toLowerCase() === lower
        ) {
          matchedIds.add(ride.ride_id);
          rideAttendees.get(ride.ride_id)?.add(rider.rider_id);
        }
      }
    }
    rider.attended_ride_ids = Array.from(matchedIds);
    rider.rides_attended = rider.attended_ride_ids.length;
    rider.total_km = rider.attended_ride_ids.reduce((sum, id) => {
      const ride = rides.find((r) => r.ride_id === id && r.status.toLowerCase() === 'approved');
      return sum + (ride ? ride.distance_km : 0);
    }, 0);
    delete rider.attended_raw;
  }

  rides = rides.map((ride) => {
    const list = Array.from(rideAttendees.get(ride.ride_id) || []);
    return {
      ...ride,
      attendees: list,
      rider_count: list.length,
    };
  });

  const completedRides = rides.filter((r) => r.status.toLowerCase() === 'approved');
  const upcomingRides = rides.filter((r) => r.status.toLowerCase() === 'upcoming');

  const uniquePlaces = new Set();
  completedRides.forEach((r) => {
    if (r.destination) uniquePlaces.add(r.destination.toLowerCase());
    (r.waypoints || []).forEach((w) => uniquePlaces.add(w.toLowerCase()));
  });

  const totalClubKm = completedRides.reduce((sum, r) => sum + (r.distance_km || 0), 0);
  const clubAge = computeClubAge(config.foundingDate);

  const media = rides
    .filter((r) => r.youtube_id || r.album_url)
    .slice(0, 6)
    .map((r) => ({
      id: r.ride_id,
      type: r.youtube_id ? 'youtube' : 'album',
      youtube_id: r.youtube_id,
      url: r.youtube_url || r.album_url,
      title_or_caption: r.title,
      date: r.date,
    }));

  const output = {
    generatedAt: new Date().toISOString(),
    source: usedSeed ? 'seed' : 'google-sheets',
    config,
    stats: {
      clubAge,
      totalClubKm,
      totalRides: completedRides.length,
      upcomingRidesCount: upcomingRides.length,
      uniquePlaces: uniquePlaces.size,
      approvedRidersCount: riders.length,
    },
    rides,
    riders,
    partners,
    media,
    settings: {},
  };

  fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
  fs.writeFileSync(OUT_PATH, JSON.stringify(output, null, 2), 'utf8');
  console.log(
    `[sync-sheets] Wrote ${OUT_PATH} (${completedRides.length} rides, ${riders.length} riders, ${totalClubKm} km)`
  );
}

main().catch((err) => {
  console.error('[sync-sheets] Error:', err);
  process.exit(1);
});
