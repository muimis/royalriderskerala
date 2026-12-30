/**
 * Build-time Google Sheets -> Static JSON sync for Royal Riders Kerala.
 *
 * - Reads `src/data/club.config.json` (plus optional `GOOGLE_SHEET_ID` env var).
 * - Pulls ONLY `Approved` / `Upcoming` rows from `Master_Routes`, `Master_Riders` / `Submissions`, and optional `Partners`.
 * - Strips all private fields (`email`, `blood_group`, `phone`, `emergency_contact`, `edit_token`).
 * - Validates output with Zod and runs a strict build-time privacy assertion (fails build on any leak).
 */

import fs from 'node:fs';
import path from 'node:path';
import { z } from 'zod';

const ROOT = process.cwd();
const CONFIG_PATH = path.join(ROOT, 'src', 'data', 'club.config.json');
const RIDES_PATH = path.join(ROOT, 'src', 'data', 'rides.json');
const GALLERY_PATH = path.join(ROOT, 'src', 'data', 'gallery.json');
const SEED_PATH = path.join(ROOT, 'src', 'data', 'seed.json');
const OUT_PATH = path.join(ROOT, 'src', 'data', 'club-data.json');

const PRIVATE_FIELDS = new Set([
  'email',
  'blood_group',
  'phone',
  'phone_number',
  'emergency_contact',
  'edit_token',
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

function computeClubAge(foundedDateStr) {
  const start = new Date(foundedDateStr);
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
  const origin = r.origin || config.originHub.name;
  const destination = r.destination || '';
  const albumUrl = String(r.album_url || '').trim();
  const ytUrl = String(r.youtube_url || '').trim();
  const socialUrl = String(r.social_url || '').trim();
  const ytId = extractYouTubeId(ytUrl || albumUrl);
  const rawStatus = String(r.status || 'Approved').trim().toLowerCase();

  return {
    ride_id: rideId,
    status: rawStatus === 'upcoming' ? 'Upcoming' : 'Approved',
    is_signature: isTrue(r.is_signature),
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
    social_url: socialUrl,
    photos: splitList(r.highlight_photos || r.photos),
    attendees: [],
    rider_count: 0,
    ...(r.sample ? { sample: true } : {}),
  };
}

function normalizeRider(s) {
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
    social_url: s.social_url || '',
    social_links: Array.isArray(s.social_links) ? s.social_links : [],
    attended_raw: attended,
    attended_ride_ids: [],
    rides_attended: 0,
    total_km: 0,
    ...(s.sample ? { sample: true } : {}),
  };
}

function assertPublicPrivacy(output) {
  const payload = {
    rides: output.rides,
    riders: output.riders,
    partners: output.partners,
    media: output.media,
  };
  const json = JSON.stringify(payload);
  for (const key of PRIVATE_FIELDS) {
    if (new RegExp(`"${key}"\\s*:`, 'i').test(json)) {
      throw new Error(`PRIVACY VIOLATION: Private field "${key}" leaked into public output.`);
    }
  }
  if (/"status"\s*:\s*"Pending"/i.test(json)) {
    throw new Error('PRIVACY VIOLATION: "Pending" status row leaked into public output.');
  }
}

async function main() {
  const config = loadJson(CONFIG_PATH);
  const sheetId = process.env.GOOGLE_SHEET_ID || config.googleSheetId;

  let rides = [];
  let riders = [];
  let partners = [];
  let usedSeed = false;

  if (sheetId) {
    console.log(`[sync-sheets] Syncing Master_Routes & Master_Riders/Submissions from Sheet: ${sheetId}`);
    try {
      const [rawRoutes, rawMasterRiders, rawSubs, rawPartners] = await Promise.all([
        fetchSheetTab(sheetId, 'Master_Routes'),
        fetchSheetTab(sheetId, 'Master_Riders').catch(() => []),
        fetchSheetTab(sheetId, 'Submissions').catch(() => []),
        fetchSheetTab(sheetId, 'Partners').catch(() => []),
      ]);

      const riderRows = rawMasterRiders.length > 0 ? rawMasterRiders : rawSubs;

      rides = rawRoutes
        .filter((r) => ['approved', 'upcoming'].includes(String(r.status || '').toLowerCase()))
        .map((r, i) => normalizeRoute(r, i, config));

      riders = riderRows
        .filter((s) => String(s.status || '').toLowerCase() === 'approved' && /^RRK-\d{4}$/i.test(String(s.rider_id || '').trim()))
        .map((s) => normalizeRider(s))
        .filter((s) => s.consent_ok);

      partners = rawPartners
        .filter((p) => String(p.status || 'approved').toLowerCase() === 'approved' && p.name)
        .map((p) => ({
          name: p.name,
          url: p.url || '',
          logo_url: p.logo_url || '',
          note: p.note || '',
          status: 'Approved',
        }));
    } catch (err) {
      console.warn('[sync-sheets] Sheet fetch failed, falling back to seed.json:', err.message);
    }
  }

  const historical = fs.existsSync(RIDES_PATH) ? loadJson(RIDES_PATH) : { rides: [], gatherings: [] };
  const historicalRides = (historical.rides || []).map((r, i) => normalizeRoute(r, i, config));
  const gatherings = historical.gatherings || [];
  const gallery = fs.existsSync(GALLERY_PATH) ? (loadJson(GALLERY_PATH).gallery || []) : [];

  if (rides.length <= 1) {
    // Merge historical Rides 001-080 with any live Sheet overrides
    const sheetById = new Map(rides.map((r) => [r.ride_id, r]));
    rides = historicalRides.map((hr) => sheetById.get(hr.ride_id) || hr);
  }

  // Enrich each ride's swipeable photo strip with distinct gallery frames
  if (gallery.length > 0) {
    rides = rides.map((ride, idx) => {
      const base = ride.photos && ride.photos.length ? [...ride.photos] : [];
      if (base.length < 2) {
        const g1 = gallery[(idx * 2) % gallery.length];
        const g2 = gallery[(idx * 2 + 1) % gallery.length];
        if (!base.includes(g1)) base.push(g1);
        if (!base.includes(g2)) base.push(g2);
      }
      return { ...ride, photos: base };
    });
  }

  if (riders.length === 0) {
    console.log('[sync-sheets] Using verified rider roster from src/data/seed.json');
    const seed = loadJson(SEED_PATH);
    riders = (seed.submissions || [])
      .filter((s) => String(s.status || '').toLowerCase() === 'approved')
      .map((s) => normalizeRider(s));
    partners = (seed.partners || []).filter(
      (p) => String(p.status || '').toLowerCase() === 'approved'
    );
  }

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
      const ride = rides.find((r) => r.ride_id === id && r.status === 'Approved');
      return sum + (ride ? ride.distance_km : 0);
    }, 0);
    delete rider.attended_raw;
    delete rider.consent_ok;
  }

  rides = rides.map((ride) => {
    const list = Array.from(rideAttendees.get(ride.ride_id) || []);
    return { ...ride, attendees: list, rider_count: list.length };
  });

  const completedRides = rides.filter((r) => r.status === 'Approved');
  const upcomingRides = rides.filter((r) => r.status === 'Upcoming');
  const signatureRides = completedRides.filter((r) => r.is_signature);

  const uniquePlaces = new Set();
  completedRides.forEach((r) => {
    if (r.destination) uniquePlaces.add(r.destination.toLowerCase());
    (r.waypoints || []).forEach((w) => uniquePlaces.add(w.toLowerCase()));
  });

  const totalClubKm = completedRides.reduce((sum, r) => sum + (r.distance_km || 0), 0);
  const clubAge = computeClubAge(config.founded_date);

  const years = completedRides
    .map((r) => Number(String(r.date || '').slice(0, 4)))
    .filter((y) => y >= 2012);
  const minYear = years.length ? Math.min(...years) : clubAge.sinceYear;
  const maxYear = new Date().getFullYear();

  const media = rides
    .filter((r) => r.youtube_id || r.album_url || r.social_url)
    .slice(0, 6)
    .map((r) => ({
      id: r.ride_id,
      type: r.youtube_id ? 'youtube' : r.social_url ? 'social' : 'album',
      youtube_id: r.youtube_id,
      url: r.youtube_url || r.album_url || r.social_url,
      title_or_caption: r.title,
      date: r.date,
    }));

  const output = {
    generatedAt: new Date().toISOString(),
    source: usedSeed ? 'seed' : 'google-sheets',
    sample: usedSeed,
    config,
    stats: {
      clubAge,
      totalClubKm,
      totalRides: Math.max(toNum(config.baseline_rides, 0), completedRides.length),
      signatureRidesCount: signatureRides.length,
      upcomingRidesCount: upcomingRides.length,
      uniquePlaces: uniquePlaces.size,
      approvedRidersCount: Math.max(toNum(config.baseline_riders, 0), riders.length),
      timelineSpan: `${minYear}–${maxYear}`,
    },
    rides,
    gatherings,
    gallery,
    riders,
    partners,
    media,
    settings: {},
  };

  // Validate schema & enforce zero-leak privacy assertion before writing
  z.object({
    stats: z.object({ totalClubKm: z.number().nonnegative() }),
    rides: z.array(z.object({ ride_id: z.string() })),
    riders: z.array(z.object({ rider_id: z.string().regex(/^RRK-\d{4}$/) })),
  }).parse(output);

  assertPublicPrivacy(output);

  fs.mkdirSync(path.dirname(OUT_PATH), { recursive: true });
  fs.writeFileSync(OUT_PATH, JSON.stringify(output, null, 2), 'utf8');
  console.log(
    `[sync-sheets] Verified & wrote ${OUT_PATH} (${completedRides.length} rides, ${signatureRides.length} signature, ${riders.length} riders, ${totalClubKm} km)`
  );
}

main().catch((err) => {
  console.error('[sync-sheets] Error:', err);
  process.exit(1);
});
