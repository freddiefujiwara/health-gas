import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { doPost } from "../src/Code.js";

// body_composition as it exists for the TANITA rows, plus the
// Withings-only columns the endpoint appends on first use.
const BASE_HEADERS = [
  "date",
  "date_precision",
  "measurement_type",
  "weight_kg",
  "bmi",
  "body_fat_percent",
  "fat_mass_kg",
  "muscle_mass_kg",
  "lean_mass_kg",
  "body_water_kg",
  "protein_mass_kg",
  "estimated_bone_mass_kg",
  "basal_metabolic_rate_kcal",
  "visceral_fat_level",
  "smi",
  "leg_muscle_score",
  "height_cm",
  "registered_height_cm",
  "waist_cm",
  "clothing_weight_kg",
  "measured_at",
  "source",
  "athlete_index",
  "appendicular_skeletal_muscle_mass_kg",
  "asm_bw_ratio",
  "mm_h2",
];
const EXTRA_HEADERS = [
  "heart_rate_bpm",
  "vascular_age_years",
  "pulse_wave_velocity_m_s",
  "nerve_health_score",
  "bone_mass_kg",
  "notes",
  "updated_at",
];
const HEADERS = [...BASE_HEADERS, ...EXTRA_HEADERS];
const rowOf = (values, headers = HEADERS) => headers.map((name) => values[name] ?? "");
const cell = (row, name, headers = HEADERS) => row[headers.indexOf(name)];
const NOW_ISO = "2026-12-06T12:00:00.000Z"; // 21:00 JST
const TOKEN = "test-ingest-token";

const measurement = (overrides = {}) => ({
  measured_at: "2026-01-02T07:30:00+09:00",
  weight_kg: 80.5,
  bmi: 28.1,
  body_fat_percent: null,
  fat_mass_kg: null,
  visceral_fat_level: null,
  lean_mass_kg: null,
  body_water_kg: null,
  bone_mass_kg: null,
  muscle_mass_kg: null,
  heart_rate_bpm: null,
  vascular_age_years: null,
  pulse_wave_velocity_m_s: null,
  nerve_health_score: null,
  source: "Withings Body Comp",
  ...overrides,
});

const post = (payload) => ({
  postData: {
    contents: typeof payload === "string" ? payload : JSON.stringify(payload),
    type: "application/json",
  },
});
const ingest = (measurements, overrides = {}) =>
  post({ action: "withings_measurements", token: TOKEN, measurements, ...overrides });

// In-memory fake sheet: rows is the grid; setValues writes into it,
// expanding as needed, and every call is recorded for assertions.
const makeSheet = (rows) => {
  const sheet = {
    rows,
    setValuesCalls: [],
    setNumberFormatCalls: [],
    getDataRange: () => ({
      getValues: () => rows.map((row) => [...row]),
    }),
    getRange: (row, col, numRows = 1, numCols = 1) => ({
      setValues: (values) => {
        sheet.setValuesCalls.push({ row, col, numRows, numCols, values });
        values.forEach((valueRow, r) => {
          while (rows.length < row + r) {
            rows.push([]);
          }
          valueRow.forEach((value, c) => {
            rows[row + r - 1][col + c - 1] = value;
          });
        });
      },
      setNumberFormat: (format) => {
        sheet.setNumberFormatCalls.push({ row, col, numRows, numCols, format });
      },
    }),
  };
  return sheet;
};

let sheet;
let insertSheet;
let scriptProperties;
let cacheStore;
let removeAll;
let lock;
let outputs;

const lastJson = () => JSON.parse(outputs.at(-1).content);

beforeEach(() => {
  vi.useFakeTimers();
  vi.setSystemTime(new Date(NOW_ISO));
  sheet = null;
  insertSheet = vi.fn((name) => {
    sheet = makeSheet([[""]]);
    sheet.name = name;
    return sheet;
  });
  vi.stubGlobal("SpreadsheetApp", {
    openById: () => ({
      getSheetByName: (name) => (sheet && name === "body_composition" ? sheet : null),
      insertSheet,
    }),
  });
  scriptProperties = { WITHINGS_INGEST_TOKEN: TOKEN };
  vi.stubGlobal("PropertiesService", {
    getScriptProperties: () => ({
      getProperty: (key) => scriptProperties[key] ?? null,
    }),
  });
  cacheStore = new Map();
  removeAll = vi.fn((keys) => keys.forEach((key) => cacheStore.delete(key)));
  vi.stubGlobal("CacheService", {
    getScriptCache: () => ({
      get: (key) => (cacheStore.has(key) ? cacheStore.get(key) : null),
      getAll: (keys) =>
        Object.fromEntries(keys.filter((key) => cacheStore.has(key)).map((key) => [key, cacheStore.get(key)])),
      putAll: (entries) => Object.entries(entries).forEach(([key, value]) => cacheStore.set(key, value)),
      removeAll,
    }),
  });
  lock = { tryLock: vi.fn(() => true), releaseLock: vi.fn() };
  vi.stubGlobal("LockService", { getScriptLock: () => lock });
  outputs = [];
  vi.stubGlobal("ContentService", {
    createTextOutput: () => {
      const output = { mimeType: null, content: null };
      output.setMimeType = (mimeType) => {
        output.mimeType = mimeType;
        return output;
      };
      output.setContent = (content) => {
        output.content = content;
        return output;
      };
      outputs.push(output);
      return output;
    },
    MimeType: { JSON: "JSON", JAVASCRIPT: "JAVASCRIPT", XML: "XML" },
  });
});

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("doPost withings_measurements authentication", () => {
  it("fails closed when WITHINGS_INGEST_TOKEN is unset", () => {
    delete scriptProperties.WITHINGS_INGEST_TOKEN;
    doPost(ingest([measurement()]));
    expect(lastJson()).toEqual({ ok: false, status: 403, error: "invalid token" });
    expect(insertSheet).not.toHaveBeenCalled();
  });

  it("rejects a mismatched or non-string token without echoing it", () => {
    doPost(ingest([measurement()], { token: "wrong-token" }));
    expect(lastJson()).toEqual({ ok: false, status: 403, error: "invalid token" });
    expect(outputs.at(-1).content).not.toContain("wrong-token");
    doPost(ingest([measurement()], { token: 12345 }));
    expect(lastJson()).toEqual({ ok: false, status: 403, error: "invalid token" });
    expect(insertSheet).not.toHaveBeenCalled();
  });

  it("rejects unknown actions, malformed bodies, and unknown top-level fields", () => {
    doPost(post({ action: "something_else", token: TOKEN, measurements: [] }));
    expect(lastJson()).toEqual({ ok: false, status: 400, error: "unknown action" });
    doPost(post("not json"));
    expect(lastJson()).toEqual({ ok: false, status: 400, error: "invalid JSON body" });
    doPost({});
    expect(lastJson()).toEqual({ ok: false, status: 400, error: "invalid request body" });
    doPost(ingest([measurement()], { extra: true }));
    expect(lastJson()).toEqual({ ok: false, status: 400, error: "unknown field" });
    expect(insertSheet).not.toHaveBeenCalled();
  });
});

describe("doPost withings_measurements insert", () => {
  it("creates body_composition with headers and stores typed values", () => {
    cacheStore.set("sheetcache:body_composition:count", "2");
    cacheStore.set("sheetcache:body_composition:0", "[]");
    cacheStore.set("sheetcache:body_composition:1", "[]");
    cacheStore.set("payloadcache:full:count", "1");
    cacheStore.set("payloadcache:full:0", "{}");
    cacheStore.set("payloadcache:activity:count", "1");

    doPost(ingest([measurement({ body_fat_percent: 28.5, heart_rate_bpm: 62, notes: "evening" })]));

    expect(lastJson()).toEqual({
      ok: true,
      action: "withings_measurements",
      received: 1,
      inserted: 1,
      updated: 0,
    });
    expect(insertSheet).toHaveBeenCalledWith("body_composition");
    expect(sheet.rows).toEqual([
      HEADERS,
      rowOf({
        date: "2026-01-02",
        date_precision: "日まで確定",
        measurement_type: "Withings Body Comp",
        weight_kg: 80.5,
        bmi: 28.1,
        body_fat_percent: 28.5,
        heart_rate_bpm: 62,
        measured_at: "2026-01-02T07:30:00+09:00",
        source: "Withings Body Comp",
        notes: "evening",
        updated_at: NOW_ISO,
      }),
    ]);
    // Text columns are plain-text formatted before writing so the
    // ISO strings and the date key stay strings.
    for (const name of ["date", "measured_at", "source", "updated_at", "notes"]) {
      expect(sheet.setNumberFormatCalls).toContainEqual({
        row: 2,
        col: HEADERS.indexOf(name) + 1,
        numRows: 1,
        numCols: 1,
        format: "@",
      });
    }
    expect(lock.tryLock).toHaveBeenCalledWith(30000);
    expect(lock.releaseLock).toHaveBeenCalledTimes(1);
    // Sheet cache and full payload cache are invalidated; the activity
    // payload does not contain this sheet and is left alone.
    expect(cacheStore.has("sheetcache:body_composition:count")).toBe(false);
    expect(cacheStore.has("sheetcache:body_composition:0")).toBe(false);
    expect(cacheStore.has("payloadcache:full:count")).toBe(false);
    expect(cacheStore.has("payloadcache:activity:count")).toBe(true);
  });

  it("appends the Withings-only columns to an existing TANITA sheet", () => {
    const tanitaRow = rowOf(
      { date: "2026-01-01", weight_kg: 81.0, measured_at: "2026-01-01T14:00:00+09:00", source: "TANITA" },
      BASE_HEADERS,
    );
    sheet = makeSheet([[...BASE_HEADERS], tanitaRow]);
    doPost(ingest([measurement({ bone_mass_kg: 3.1 })]));
    expect(lastJson().inserted).toBe(1);
    expect(insertSheet).not.toHaveBeenCalled();
    // Existing columns keep their order; extras land at the end and
    // the TANITA row is untouched.
    expect(sheet.rows[0]).toEqual(HEADERS);
    expect(sheet.rows[1]).toEqual(tanitaRow);
    expect(cell(sheet.rows[2], "bone_mass_kg")).toBe(3.1);
    expect(cell(sheet.rows[2], "estimated_bone_mass_kg")).toBe("");
  });

  it("initializes an existing empty sheet and defaults source and notes", () => {
    sheet = makeSheet([[""]]);
    const item = measurement();
    delete item.source;
    doPost(ingest([item]));
    expect(lastJson().inserted).toBe(1);
    expect(insertSheet).not.toHaveBeenCalled();
    expect(sheet.rows[0]).toEqual(HEADERS);
    expect(cell(sheet.rows[1], "source")).toBe("Withings Body Comp");
    expect(cell(sheet.rows[1], "notes")).toBe("");
  });

  it("accepts numeric strings and stores them as numbers; empty strings are empty cells", () => {
    doPost(
      ingest([measurement({ weight_kg: "80.5", bmi: "", body_fat_percent: "28.5" })]),
    );
    expect(lastJson().inserted).toBe(1);
    expect(cell(sheet.rows[1], "weight_kg")).toBe(80.5);
    expect(typeof cell(sheet.rows[1], "weight_kg")).toBe("number");
    expect(cell(sheet.rows[1], "bmi")).toBe("");
    expect(cell(sheet.rows[1], "body_fat_percent")).toBe(28.5);
  });

  it("merges duplicate instants within one batch and inserts the rest", () => {
    doPost(
      ingest([
        measurement(),
        measurement({ weight_kg: null, body_fat_percent: 28.5 }),
        measurement({ measured_at: "2026-12-05T21:00:00+09:00", weight_kg: 90.1 }),
      ]),
    );
    expect(lastJson()).toEqual({
      ok: true,
      action: "withings_measurements",
      received: 3,
      inserted: 2,
      updated: 0,
    });
    expect(sheet.rows).toHaveLength(3);
    expect(cell(sheet.rows[1], "weight_kg")).toBe(80.5);
    expect(cell(sheet.rows[1], "body_fat_percent")).toBe(28.5);
    expect(cell(sheet.rows[2], "weight_kg")).toBe(90.1);
    expect(cell(sheet.rows[2], "date")).toBe("2026-12-05");
  });

  it("derives the date key in JST, not in the posted offset", () => {
    // 2026-01-01T22:30Z is 2026-01-02 07:30 in Tokyo.
    doPost(ingest([measurement({ measured_at: "2026-01-01T22:30:00Z" })]));
    expect(cell(sheet.rows[1], "date")).toBe("2026-01-02");
  });
});

describe("doPost withings_measurements upsert", () => {
  const existingRow = () =>
    rowOf({
      date: "2026-01-02",
      date_precision: "日まで確定",
      measurement_type: "Withings Body Comp",
      weight_kg: 80.5,
      bmi: 28.1,
      measured_at: "2026-01-02T07:30:00+09:00",
      source: "Withings Body Comp",
      updated_at: "2026-12-06T11:57:00.000Z",
    });

  it("fills in later body composition without erasing stored values", () => {
    sheet = makeSheet([HEADERS, existingRow()]);
    // Same instant in UTC, weight not re-sent, body fat now present.
    doPost(
      ingest([
        measurement({
          measured_at: "2026-01-01T22:30:00Z",
          weight_kg: null,
          bmi: null,
          body_fat_percent: 28.5,
          fat_mass_kg: 25.6,
        }),
      ]),
    );
    expect(lastJson()).toEqual({
      ok: true,
      action: "withings_measurements",
      received: 1,
      inserted: 0,
      updated: 1,
    });
    expect(sheet.rows).toHaveLength(2);
    // The stored +09:00 representation and the stored weight survive.
    expect(cell(sheet.rows[1], "measured_at")).toBe("2026-01-02T07:30:00+09:00");
    expect(cell(sheet.rows[1], "weight_kg")).toBe(80.5);
    expect(cell(sheet.rows[1], "body_fat_percent")).toBe(28.5);
    expect(cell(sheet.rows[1], "fat_mass_kg")).toBe(25.6);
    expect(cell(sheet.rows[1], "updated_at")).toBe(NOW_ISO);
  });

  it("matches a Date cell and rewrites it as an ISO string", () => {
    const row = existingRow();
    row[HEADERS.indexOf("measured_at")] = new Date("2026-01-01T22:30:00Z");
    sheet = makeSheet([HEADERS, row]);
    doPost(ingest([measurement({ body_fat_percent: 28.5 })]));
    expect(lastJson().updated).toBe(1);
    expect(sheet.rows).toHaveLength(2);
    expect(cell(sheet.rows[1], "measured_at")).toBe("2026-01-02T07:30:00+09:00");
  });

  it("never overwrites a TANITA row at the same instant", () => {
    const tanitaRow = rowOf({
      date: "2026-01-02",
      weight_kg: 81.0,
      measured_at: "2026-01-02T07:30:00+09:00",
      source: "TANITA",
    });
    sheet = makeSheet([HEADERS, tanitaRow]);
    doPost(ingest([measurement()]));
    expect(lastJson().inserted).toBe(1);
    expect(lastJson().updated).toBe(0);
    expect(sheet.rows).toHaveLength(3);
    expect(sheet.rows[1]).toEqual(tanitaRow);
    expect(cell(sheet.rows[2], "weight_kg")).toBe(80.5);
  });

  it("refuses to write when the existing header differs", () => {
    const rows = [["measured_at", "weight"], ["2026-12-05T21:00:00+09:00", 90.1]];
    sheet = makeSheet(rows);
    doPost(ingest([measurement()]));
    expect(lastJson()).toEqual({
      ok: false,
      status: 409,
      error: "body_composition header mismatch",
    });
    expect(rows).toEqual([
      ["measured_at", "weight"],
      ["2026-12-05T21:00:00+09:00", 90.1],
    ]);
    expect(sheet.setValuesCalls).toEqual([]);
    expect(lock.releaseLock).toHaveBeenCalledTimes(1);
  });

  it("returns busy without writing when the script lock is held", () => {
    lock.tryLock.mockReturnValue(false);
    doPost(ingest([measurement()]));
    expect(lastJson()).toEqual({ ok: false, status: 409, error: "busy" });
    expect(insertSheet).not.toHaveBeenCalled();
    expect(lock.releaseLock).not.toHaveBeenCalled();
  });
});

describe("doPost withings_measurements validation", () => {
  const invalidBatches = [
    ["measurements is not an array", "nope", "measurements must be a non-empty array"],
    ["measurements is empty", [], "measurements must be a non-empty array"],
    [
      "batch over the limit",
      Array.from({ length: 101 }, () => measurement()),
      "measurements exceeds the batch limit of 100",
    ],
    ["item is not an object", [42], "measurements[0] is invalid"],
    [
      "unknown measurement field",
      [measurement({ steps: 100 })],
      "measurements[0] has an unknown field",
    ],
    [
      "measured_at without offset",
      [measurement({ measured_at: "2026-01-02T07:30:00" })],
      "measurements[0].measured_at is invalid",
    ],
    [
      "measured_at is not a real date",
      [measurement({ measured_at: "2026-02-30T20:56:00+09:00" })],
      "measurements[0].measured_at is invalid",
    ],
    [
      "measured_at hour out of range",
      [measurement({ measured_at: "2026-12-06T25:56:00+09:00" })],
      "measurements[0].measured_at is invalid",
    ],
    [
      "measured_at in the future",
      [measurement({ measured_at: "2026-12-08T20:56:00+09:00" })],
      "measurements[0].measured_at is invalid",
    ],
    [
      "all numeric fields null",
      [measurement({ weight_kg: null, bmi: null })],
      "measurements[0] has no measurement values",
    ],
    [
      "weight out of range",
      [measurement({ weight_kg: 900 })],
      "measurements[0].weight_kg is invalid",
    ],
    [
      "weight is a boolean",
      [measurement({ weight_kg: true })],
      "measurements[0].weight_kg is invalid",
    ],
    [
      "weight is a non-numeric string",
      [measurement({ weight_kg: "80.5kg" })],
      "measurements[0].weight_kg is invalid",
    ],
    [
      "body fat percent over 100",
      [measurement({ body_fat_percent: 120 })],
      "measurements[0].body_fat_percent is invalid",
    ],
    [
      "fat mass exceeds weight",
      [measurement({ fat_mass_kg: 95 })],
      "measurements[0].fat_mass_kg is invalid",
    ],
    [
      "heart rate out of range",
      [measurement({ heart_rate_bpm: 10 })],
      "measurements[0].heart_rate_bpm is invalid",
    ],
    [
      "source is not a string",
      [measurement({ source: 42 })],
      "measurements[0].source is invalid",
    ],
    [
      "notes too long",
      [measurement({ notes: "x".repeat(501) })],
      "measurements[0].notes is invalid",
    ],
  ];

  it.each(invalidBatches)("rejects %s", (label, measurements, error) => {
    doPost(ingest(measurements));
    expect(lastJson()).toEqual({ ok: false, status: 400, error });
    expect(insertSheet).not.toHaveBeenCalled();
  });

  it("rejects the whole batch when a later item is invalid", () => {
    doPost(ingest([measurement(), measurement({ weight_kg: -1 })]));
    expect(lastJson()).toEqual({
      ok: false,
      status: 400,
      error: "measurements[1].weight_kg is invalid",
    });
    expect(insertSheet).not.toHaveBeenCalled();
  });
});
