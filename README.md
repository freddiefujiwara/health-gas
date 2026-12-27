# Google Sheet Health Manager

This is a Google Apps Script project that provides a web API for the
health data stored in the "health" Google Sheet (Karasapo nutrition records,
TANITA body composition, steps from Apple Health, and medication
records). Reads are JSON/JSONP; the one write endpoint records Withings
Body Comp measurements posted by the home server.

## Features

- Provides a JSON and JSONP web API to read the sheet's content.
- Can return all sheets at once, or a single sheet via the `sheet` parameter.
- Requires authentication: a verified Google ID token, an owner session token, or a share token.
- Accepts Withings measurements via `doPost()` (see below), authenticated
  by the `WITHINGS_INGEST_TOKEN` script property.
- Includes a local testing setup using Vitest.
- Easy to build and deploy with npm scripts.
- Provides an OpenAPI specification in `openapi.yaml`.

## How it Works

### `doGet()`

This function works as a web API. When you access the script's deployment URL,
it reads data from the sheets in the `health` spreadsheet (`overview`,
`daily_nutrition`, `steps`, `meals`, `body_composition`, `body_segments`,
`goals_settings`, `data_dictionary`, `lab_results`, `chat_activity`,
`chat_activity_hours`, `chat_activity_daily_hours`, `sleep_estimates`,
`work_hours`, `home_hours`, `home_segments`, `work_segments`,
`cpap_reports`) and returns them as a single
JSON object keyed by sheet name. The first row of each sheet is used as the keys.

- Add `?sheet=steps` to get only one sheet (returned as an array of rows).
- Add `?callback=myFunction` for a JSONP response.

Every request requires a verified Google ID token, an owner session
token, or a share token; unauthenticated requests are rejected.
ID tokens are verified locally (RS256) against Google's public keys:
the `GOOGLE_JWKS_JSON` script property cache first, then an embedded
key snapshot, so sign-in spends no UrlFetch and keeps working while
the UrlFetch quota is exhausted. Only an unknown `kid` (key rotation)
fetches the current JWKS once and caches it in `GOOGLE_JWKS_JSON`;
if that fetch fails, verification fails closed.

- Add `?scope=activity` for the smaller activity-only payload (activity,
  sleep, and work/home hours sheets).
- Add `?action=weekly_rss` for the weekly review RSS feed.
- Add `?action=apple_health&token=...` for the Apple Health import
  endpoint used by an iOS Shortcut: GET returns unsent measurement
  samples (`weight`, `bodyFatPercentage`, `leanBodyMass`, `bmi`, and
  estimated `sleep` with `endDatetime`) as
  `{"samples":[...],"remaining":N}`, and POST with body
  `{"ids":[...]}` marks them sent. Gated by the `APPLE_HEALTH_TOKEN`
  script property. All history is in scope.
- Add `?action=statusboard_summary&token=<redacted> for the
  StatusBoard widget's read-only summary:
  `{"ok":true,"weightDeltaKg":-0.3,"weightAsOf":"<ISO 8601 +09:00>",
  "sleepMinutes":390,"sleepAsOf":"<YYYY-MM-DD>",
  "stepsPreviousDay":12345,"stepsAsOf":"<YYYY-MM-DD>"}`. `weightDeltaKg`
  is the latest `body_composition` weight minus the previous
  measurement's (the weight itself is never returned), and the sleep
  fields are the latest `sleep_estimates` row's estimated duration
  and wake-up date, and the steps fields are the latest completed
  `steps` row before today (Asia/Tokyo; today's partial row never
  counts); fields without usable data are `null`. Gated by
  the `STATUSBOARD_TOKEN` script property and fails closed (while
  unset, or on a token mismatch, the response is only
  `{"ok":false}`); owner/share sessions do not substitute for it.
- Add `?action=urlfetch_stats&token=<URLFETCH_STATS_TOKEN>` for the
  UrlFetch daily consumption counts: `{"ok":true,"counts":{...}}`
  for the most recent 14 days (Pacific-Time days, the quota reset
  boundary). Gated by the dedicated stats-only
  `URLFETCH_STATS_TOKEN` script property and fails closed while it
  is unset or empty; owner authentication (ID token or owner
  session) also works, share tokens do not, and the stats token
  opens nothing else. Set the property on each project (staging
  and production); its value is never committed.
- Responses are served from a payload cache that a time-driven trigger
  refreshes every 5 minutes.

### `doPost()` (Withings ingest)

`POST` a JSON body to record Withings Body Comp measurements in the
`body_composition` sheet, alongside the clinic TANITA rows (there is
no Withings-only sheet). Columns `body_composition` does not have yet
(`heart_rate_bpm`, `vascular_age_years`, `pulse_wave_velocity_m_s`,
`nerve_health_score`, `bone_mass_kg`, `notes`, `updated_at`) are
appended to the header row on first use; existing columns and rows
are left as they are:

```json
{
  "action": "withings_measurements",
  "token": "<WITHINGS_INGEST_TOKEN script property>",
  "measurements": [
    {
      "measured_at": "2026-01-02T07:30:00+09:00",
      "weight_kg": 80.5,
      "bmi": 28.1,
      "body_fat_percent": null,
      "source": "Withings Body Comp"
    }
  ]
}
```

- Authentication fails closed: while `WITHINGS_INGEST_TOKEN` is unset, or
  the token mismatches, every request is refused with
  `{ "ok": false, "status": 403, "error": "invalid token" }`.
- At most 100 measurements per request. `measured_at` must be an ISO 8601
  datetime with an offset. Numeric fields (`weight_kg`, `bmi`,
  `body_fat_percent`, `fat_mass_kg`, `visceral_fat_level`, `lean_mass_kg`,
  `body_water_kg`, `bone_mass_kg`, `muscle_mass_kg`, `heart_rate_bpm`,
  `vascular_age_years`, `pulse_wave_velocity_m_s`, `nerve_health_score`)
  accept JSON numbers or numeric strings within plausible ranges;
  `null`/missing/empty string means "no value". At least one numeric
  field must be present per measurement. Unknown fields reject the
  whole batch, as does any invalid value.
- Rows are keyed by the `measured_at` instant plus the Withings
  source, so reposting is idempotent and a TANITA row at the same
  instant is never overwritten. An existing row is merged: non-null
  incoming values overwrite, null/missing keeps the stored value, so
  body-composition fields that arrive later fill in. `date` is the
  JST date of `measured_at`, `date_precision` is `日まで確定`, and
  `measurement_type` / `source` mark the row as Withings (`source`
  defaults to `Withings Body Comp`); `notes` is optional.
- `measured_at` and `updated_at` (the execution time) are stored as ISO
  strings; numeric fields are stored as real numbers with empty cells
  for missing values. If the existing `body_composition` header lacks
  an expected column, the request fails without touching the sheet.
- Success returns `{ "ok": true, "action": "withings_measurements",
  "received": N, "inserted": X, "updated": Y }`. The sheet and payload
  caches are invalidated after a write.

## API Specification

An OpenAPI 3.0 specification is available in [`openapi.yaml`](openapi.yaml).
It documents the `doGet()` endpoint, including the optional `sheet`, `token`,
and `callback` parameters, and the `doPost()` Withings ingest.

## Local Development

This project uses Node.js and npm for local testing and building.

### Setup

1.  Clone this repository to your computer.
2.  Install the necessary developer packages by running:
    ```bash
    npm install
    ```

### Available Scripts

-   **Run tests:**
    ```bash
    npm test
    ```
    This command runs all tests with Vitest and shows a code coverage report.

-   **Build the script for deployment:**
    ```bash
    npm run build
    ```
    This command takes the source code from `src/Code.js` and creates a Google
    Apps Script compatible file at `dist/Code.gs`.

-   **Deploy the script:**
    ```bash
    npm run deploy
    ```
    This command uses `clasp` to upload the contents of the `dist/` folder to
    your Google Apps Script project. You must have `clasp` installed and
    configured for this to work.

## Staging

Setting the `SPREADSHEET_ID` script property makes the web app open that
spreadsheet instead of the built-in production one. The staging project
(`health-gas-staging`) uses this to serve a dummy-data copy; production
leaves the property unset.
