import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');
const RIDES_PATH = path.join(ROOT, 'src', 'data', 'club-data.json');
const OUT_PATH = path.join(ROOT, 'src', 'data', 'routes-geo.json');

// Thiruvananthapuram origin [lat, lng]
const TVM_LAT = 8.5241;
const TVM_LNG = 76.9366;

const extraDestinations = [
  { ride_id: 'EXP-NEPAL', end_lat: 27.7172, end_lng: 85.324 },
  { ride_id: 'EXP-BHUTAN', end_lat: 27.4728, end_lng: 89.6393 },
  { ride_id: 'RIDE-152', end_lat: 8.9635, end_lng: 77.0652 },
  { ride_id: 'RIDE-14TH', end_lat: 8.7642, end_lng: 77.0872 },
];

function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

function simplifyCoords(coords, maxPoints = 48) {
  if (!Array.isArray(coords) || coords.length <= 2) return coords || [];
  const step = Math.max(1, Math.floor(coords.length / maxPoints));
  const out = [];
  for (let i = 0; i < coords.length; i += step) {
    const [lng, lat] = coords[i];
    out.push([Number(lng.toFixed(3)), Number(lat.toFixed(3))]);
  }
  const last = coords[coords.length - 1];
  const lastRounded = [Number(last[0].toFixed(3)), Number(last[1].toFixed(3))];
  const prev = out[out.length - 1];
  if (!prev || prev[0] !== lastRounded[0] || prev[1] !== lastRounded[1]) {
    out.push(lastRounded);
  }
  return out;
}

function fallbackCurvedArc(lat1, lng1, lat2, lng2) {
  const pts = [];
  const dx = lng2 - lng1;
  const dy = lat2 - lat1;
  const steps = 14;
  for (let i = 0; i <= steps; i++) {
    const t = i / steps;
    const bend = Math.sin(t * Math.PI) * 0.12;
    const lng = lng1 + dx * t - dy * bend;
    const lat = lat1 + dy * t + dx * bend;
    pts.push([Number(lng.toFixed(3)), Number(lat.toFixed(3))]);
  }
  return pts;
}

async function fetchOsrmRoute(lat2, lng2) {
  const url = `https://router.project-osrm.org/route/v1/driving/${TVM_LNG},${TVM_LAT};${lng2},${lat2}?overview=simplified&geometries=geojson`;
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 5000);
  try {
    const res = await fetch(url, { signal: controller.signal });
    clearTimeout(timer);
    if (!res.ok) return null;
    const json = await res.json();
    const coords = json?.routes?.[0]?.geometry?.coordinates;
    if (Array.isArray(coords) && coords.length >= 2) {
      return simplifyCoords(coords, 48);
    }
    return null;
  } catch {
    clearTimeout(timer);
    return null;
  }
}

async function main() {
  const raw = JSON.parse(fs.readFileSync(RIDES_PATH, 'utf8'));
  const allTargets = [
    ...(raw.rides || []).map((r) => ({
      ride_id: r.ride_id,
      end_lat: Number(r.end_lat),
      end_lng: Number(r.end_lng),
    })),
    ...extraDestinations,
  ];

  // Dedupe identical coordinate pairs so we don't spam OSRM for repeated coords
  const coordCache = new Map();
  const routes = {};
  let osrmHits = 0;
  let fallbacks = 0;

  for (const item of allTargets) {
    if (!Number.isFinite(item.end_lat) || !Number.isFinite(item.end_lng)) continue;
    const key = `${item.end_lat.toFixed(4)},${item.end_lng.toFixed(4)}`;

    if (coordCache.has(key)) {
      routes[item.ride_id] = coordCache.get(key);
      continue;
    }

    const coords = await fetchOsrmRoute(item.end_lat, item.end_lng);
    if (coords) {
      osrmHits++;
      coordCache.set(key, coords);
      routes[item.ride_id] = coords;
    } else {
      fallbacks++;
      const fb = fallbackCurvedArc(TVM_LAT, TVM_LNG, item.end_lat, item.end_lng);
      coordCache.set(key, fb);
      routes[item.ride_id] = fb;
    }
    await sleep(110);
  }

  const out = {
    generatedAt: new Date().toISOString(),
    origin: [TVM_LNG, TVM_LAT],
    totalRoutes: Object.keys(routes).length,
    osrmHits,
    fallbacks,
    routes,
  };

  fs.writeFileSync(OUT_PATH, JSON.stringify(out));
  console.log(`[fetch-road-routes] Wrote ${OUT_PATH} (${out.totalRoutes} routes: ${osrmHits} OSRM, ${fallbacks} fallback)`);
}

main();
