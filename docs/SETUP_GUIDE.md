# Royal Riders Kerala — Complete Zero-Backend Setup Guide

Follow these 5 steps in order. Nothing is needed on a paid server—total hosting cost is **$0/month**.

---

## Step 1: Create the Google Sheet (10 minutes)

Create a new Google Sheet named **`RRK Club Database`** and create these **5 tabs** with the exact column headers in Row 1:

### Tab 1: `Rides`
`ride_id` | `status` | `title` | `date` | `origin` | `destination` | `waypoints` | `round_trip` | `distance_km` | `duration_text` | `elevation_max_m` | `start_lat` | `start_lng` | `end_lat` | `end_lng` | `terrain` | `season_best` | `difficulty` | `ride_lead` | `summary` | `album_url` | `highlight_photos` | `attendees`
- **`round_trip`**: Insert → Checkbox (`TRUE` or `FALSE`).
- **`distance_km`, `duration_text`, `start_lat`, `start_lng`, `end_lat`, `end_lng`**: Leave blank—Google Apps Script fills these automatically when you enter `origin` and `destination`.
- **`status`**: Use `Pending`, `Approved`, or `Upcoming`.

### Tab 2: `Riders`
`rider_id` | `status` | `name` | `nickname` | `district` | `bike_model` | `member_since` | `role` | `story` | `photo_url` | `email` | `edit_token`
- **`rider_id`**: Leave blank for new applicants. Setting `status` to `Approved` auto-assigns `RRK-0001`, `RRK-0002`, etc.
- **`email` & `edit_token`**: Strictly private—automatically stripped by the build script and never published.

### Tab 3: `Attendance` (2-Way Ride ↔ Rider Link)
`ride_id` | `rider_id` | `role` | `status`
- Links any `RIDE-XXX` to any `RRK-XXXX`. Both the Ride Dossier and the Rider Profile update automatically without double-counting KM.

### Tab 4: `Media`
`id` | `status` | `type` | `url` | `youtube_id` | `title_or_caption` | `cover_image_url` | `ride_id` | `date`
- **`type`**: `youtube`, `instagram`, or `facebook`.

### Tab 5: `Settings`
`key` | `value`
- Example rows: `featured_ride_id` | `RIDE-058`

### Share Sheet for Read-Only Build Sync
- Click **Share → General access → Anyone with the link (Viewer)**.
- Copy the **Sheet ID** from the URL (`https://docs.google.com/spreadsheets/d/<SHEET_ID>/edit`).

---

## Step 2: Install Google Apps Script (5 minutes)

1. In your Google Sheet, open **Extensions → Apps Script**.
2. Delete the default code and paste the entire contents of `docs/google-apps-script.gs`.
3. Click **Save**, reload your Google Sheet, and you will see a new **RRK Automation** menu.
4. Click **Deploy → New deployment → Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Copy the **Web App URL** (used for Tally webhooks below).

---

## Step 3: Create 3 Free Tally.so Forms (10 minutes)

Create 3 simple forms on [tally.so](https://tally.so) and paste their URLs into `club.config.json` (`forms`):

1. **Rider Registration (`joinTallyUrl`)** → Connect directly to the `Riders` tab via Tally's native Google Sheets integration (set default hidden field `status = Pending`).
2. **Single-Use Edit Request (`editRequestTallyUrl`)** → Fields: `rider_id` (pre-filled from URL `?rider_id=RRK-XXXX`), `edit_token`, and updated fields (`bike_model`, `district`, `story`, `photo_url`). Point Tally Webhook to your Apps Script Web App URL with hidden `type = rider_edit`.
3. **Ride Participation / New Ride Log (`rideLogTallyUrl`)** → Fields: `rider_id`, `ride_id` (if existing, e.g. `RIDE-029`) OR `origin`, `destination`, `waypoints`, `round_trip`, `date`, `album_url`.

---

## Step 4: GitHub & Cloudflare Pages ($0/month)

1. Push this repo to **GitHub**.
2. In GitHub **Settings → Secrets and variables → Actions**, add:
   - `GOOGLE_SHEET_ID` (from Step 1)
   - `CLOUDFLARE_API_TOKEN` (Cloudflare Dashboard → My Profile → API Tokens → *Edit Cloudflare Workers* template)
   - `CLOUDFLARE_ACCOUNT_ID` (from your Cloudflare Dashboard URL/sidebar)
3. Connect `royalriderskerala.com` in Cloudflare Dashboard → **Workers & Pages → royal-riders-kerala → Custom Domains**.
4. GitHub Actions (`.github/workflows/sync-and-deploy.yml`) will automatically sync your Sheet and redeploy every 6 hours (or whenever you click **Run workflow**).
