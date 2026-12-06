# Google Sheet Health Manager

This is a Google Apps Script project that provides a read-only web API for the
health data stored in the "health" Google Sheet (Karasapo nutrition records,
TANITA body composition, steps from Apple Health, and medication
records).

## Features

- Provides a JSON and JSONP web API to read the sheet's content.
- Can return all sheets at once, or a single sheet via the `sheet` parameter.
- Requires authentication: a verified Google ID token, an owner session token, or a share token.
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
`work_hours`, `home_hours`, `home_segments`) and returns them as a single
JSON object keyed by sheet name. The first row of each sheet is used as the keys.

- Add `?sheet=steps` to get only one sheet (returned as an array of rows).
- Add `?callback=myFunction` for a JSONP response.

Every request requires a verified Google ID token, an owner session
token, or a share token; unauthenticated requests are rejected.

- Add `?scope=activity` for the smaller activity-only payload (activity,
  sleep, and work/home hours sheets).
- Add `?action=weekly_rss` for the weekly review RSS feed.
- Add `?action=apple_health&token=...` for the Apple Health import
  endpoint used by an iOS Shortcut: GET returns unsent measurement
  samples (`weight`, `bodyFatPercentage`, `leanBodyMass`, `bmi`) as
  `{"samples":[...]}`, and POST with body `{"ids":[...]}` marks them
  sent. Gated by the `APPLE_HEALTH_TOKEN` script property. The initial
  scope is the latest measurement set plus later ones
  (`APPLE_HEALTH_SINCE` script property; move it earlier to backfill).
- Responses are served from a payload cache that a time-driven trigger
  refreshes every 5 minutes.

## API Specification

An OpenAPI 3.0 specification is available in [`openapi.yaml`](openapi.yaml).
It documents the `doGet()` endpoint, including the optional `sheet`, `token`,
and `callback` parameters.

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
