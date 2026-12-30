import { z } from 'zod';

export const PRIVATE_FIELD_NAMES = [
  'email',
  'blood_group',
  'phone',
  'phone_number',
  'emergency_contact',
  'edit_token',
  'whatsapp',
  'admin_notes',
] as const;

export const RouteSchema = z.object({
  ride_id: z.string().min(1),
  status: z.enum(['Approved', 'Upcoming']),
  is_signature: z.boolean().default(false),
  title: z.string().min(1),
  date: z.string(),
  origin: z.string().min(1),
  destination: z.string().min(1),
  waypoints: z.array(z.string()).default([]),
  round_trip: z.boolean().default(false),
  distance_km: z.number().nonnegative().default(0),
  duration_text: z.string().default(''),
  elevation_max_m: z.number().nonnegative().default(0),
  start_lat: z.number(),
  start_lng: z.number(),
  end_lat: z.number(),
  end_lng: z.number(),
  terrain: z.string().default('Ghats'),
  season_best: z.string().default('All Year'),
  difficulty: z.string().default('Moderate'),
  ride_lead: z.string().default(''),
  summary: z.string().default(''),
  album_url: z.string().default(''),
  youtube_id: z.string().default(''),
  youtube_url: z.string().default(''),
  social_url: z.string().default(''),
  attendees: z.array(z.string()).default([]),
  rider_count: z.number().nonnegative().default(0),
  sample: z.boolean().optional(),
});

export const RiderSchema = z.object({
  rider_id: z.string().regex(/^RRK-\d{4}$/),
  status: z.literal('Approved'),
  name: z.string().min(1),
  district: z.string().default('Kerala'),
  member_since: z.string().default('2012'),
  bike_model: z.string().default('Royal Enfield'),
  photo_url: z.string().default(''),
  story: z.string().default(''),
  role: z.string().default('Rider'),
  attended_ride_ids: z.array(z.string()).default([]),
  rides_attended: z.number().nonnegative().default(0),
  total_km: z.number().nonnegative().default(0),
  sample: z.boolean().optional(),
});

export const PartnerSchema = z.object({
  name: z.string().min(1),
  url: z.string().default(''),
  logo_url: z.string().default(''),
  note: z.string().default(''),
  status: z.literal('Approved'),
  sample: z.boolean().optional(),
});

export const ClubDataSchema = z.object({
  generatedAt: z.string(),
  source: z.enum(['google-sheets', 'seed']),
  sample: z.boolean().default(false),
  config: z.record(z.string(), z.unknown()),
  stats: z.object({
    clubAge: z.object({
      years: z.number(),
      months: z.number(),
      label: z.string(),
      exactLabel: z.string(),
      sinceYear: z.number(),
    }),
    totalClubKm: z.number().nonnegative(),
    totalRides: z.number().nonnegative(),
    signatureRidesCount: z.number().nonnegative(),
    upcomingRidesCount: z.number().nonnegative(),
    uniquePlaces: z.number().nonnegative(),
    approvedRidersCount: z.number().nonnegative(),
    timelineSpan: z.string(),
  }),
  rides: z.array(RouteSchema),
  riders: z.array(RiderSchema),
  partners: z.array(PartnerSchema),
  media: z.array(z.record(z.string(), z.unknown())),
  settings: z.record(z.string(), z.unknown()),
});

/**
 * Build-time privacy assertion: throws immediately if any private field
 * or non-public status appears anywhere in public data.
 */
export function assertPublicPrivacy(data: unknown): void {
  const json = JSON.stringify(data);
  for (const key of PRIVATE_FIELD_NAMES) {
    const pattern = new RegExp(`"${key}"\\s*:`, 'i');
    if (pattern.test(json)) {
      throw new Error(`PRIVACY VIOLATION: Private field "${key}" detected in public output.`);
    }
  }
  if (/"status"\s*:\s*"Pending"/i.test(json)) {
    throw new Error('PRIVACY VIOLATION: "Pending" row detected in public output.');
  }
}
