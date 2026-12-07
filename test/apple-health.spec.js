import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  appleHealthDatetime_,
  appleHealthLatestDatetime_,
  appleHealthBloodPressureSamplesFromRows_,
  appleHealthSamplesFromRows_,
  buildAppleHealthSamples_,
  doGet,
  doPost,
  parseAppleHealthMarkIds_,
} from "../src/Code.js";

// Minimal GAS mocks for the Apple Health endpoint.
const sheets = new Map();
const makeSheet = (rows) => ({
  rows,
  getDataRange: vi.fn(function () {
    return { getValues: () => this.rows.map((row) => [...row]) };
  }),
  appendRow: vi.fn(function (row) {
    this.rows.push([...row]);
  }),
  getLastRow: vi.fn(function () {
    return this.rows.length;
  }),
  getRange: vi.fn(function (row, col, numRows, numCols) {
    const sheet = this;
    return {
      setValues: (values) => {
        values.forEach((valueRow, i) => {
          sheet.rows[row - 1 + i] = [...valueRow];
        });
      },
    };
  }),
});

const mockSpreadsheet = {
  getSheetByName: vi.fn((name) => sheets.get(name) || null),
  insertSheet: vi.fn((name) => {
    const sheet = makeSheet([]);
    sheets.set(name, sheet);
    return sheet;
  }),
};

const mockContentService = {
  createTextOutput: vi.fn().mockReturnThis(),
  setMimeType: vi.fn().mockReturnThis(),
  setContent: vi.fn(),
  MimeType: { JSON: "JSON", JAVASCRIPT: "JAVASCRIPT", XML: "XML" },
};

global.SpreadsheetApp = { openById: vi.fn().mockReturnValue(mockSpreadsheet) };
global.ContentService = mockContentService;
global.Utilities = {
  formatDate: vi.fn().mockReturnValue("2026-08-23T00:00:00+09:00"),
  DigestAlgorithm: { SHA_256: "SHA_256" },
  computeDigest: vi.fn().mockReturnValue(Array.from({ length: 32 }, () => 0)),
  getUuid: vi.fn().mockReturnValue("00000000-0000-4000-8000-000000000001"),
};
global.CacheService = {
  getScriptCache: vi.fn().mockImplementation(() => ({
    get: vi.fn().mockReturnValue(null),
    getAll: vi.fn().mockReturnValue({}),
    putAll: vi.fn(),
  })),
};

const scriptProperties = {};
global.PropertiesService = {
  getScriptProperties: vi.fn().mockImplementation(() => ({
    getProperty: vi.fn().mockImplementation((key) => scriptProperties[key] ?? null),
    setProperty: vi.fn().mockImplementation((key, value) => {
      scriptProperties[key] = value;
    }),
  })),
};

const lastJson = () => JSON.parse(mockContentService.setContent.mock.calls.at(-1)[0]);

const bodyRows = [
  ["date", "weight_kg", "bmi", "body_fat_percent", "lean_mass_kg", "measured_at"],
  ["2026-10-17", 91.5, 32.4, 28.6, 62.0, "2026-10-17T14:00:00+09:00"],
  ["2026-11-21", "88.9", "31.5", "29.4", "62.8", "2026-11-21T13:44:00+09:00"],
];

describe("appleHealthDatetime_", () => {
  it("prefers measured_at and keeps its timezone", () => {
    expect(
      appleHealthDatetime_({ date: "2026-11-21", measured_at: "2026-11-21T13:44:00+09:00" })
    ).toBe("2026-11-21T13:44:00+09:00");
  });

  it("falls back to date at midnight JST and rejects month-only dates", () => {
    expect(appleHealthDatetime_({ date: "2026-11-21" })).toBe("2026-11-21T00:00:00+09:00");
    expect(appleHealthDatetime_({ date: "2018-09" })).toBeNull();
    expect(appleHealthDatetime_({ date: "2026-02-30" })).toBeNull();
    expect(appleHealthDatetime_({})).toBeNull();
    expect(appleHealthDatetime_(null)).toBeNull();
  });

  it("adds JST to a timezone-less datetime", () => {
    expect(appleHealthDatetime_({ datetime: "2026-12-06T07:30" })).toBe(
      "2026-12-06T07:30:00+09:00"
    );
  });
});

describe("appleHealthSamplesFromRows_", () => {
  it("emits only the four agreed types with numeric values", () => {
    const samples = appleHealthSamplesFromRows_(
      [
        {
          date: "2026-11-21",
          measured_at: "2026-11-21T13:44:00+09:00",
          weight_kg: "88.9",
          bmi: 31.5,
          body_fat_percent: 29.4,
          lean_mass_kg: 62.8,
          visceral_fat_level: 17,
        },
      ],
      "body_composition"
    );
    expect(samples).toEqual([
      {
        id: "body_composition:2026-11-21T13:44:00+09:00:weight",
        type: "weight",
        value: 88.9,
        unit: "kg",
        datetime: "2026-11-21T13:44:00+09:00",
      },
      {
        id: "body_composition:2026-11-21T13:44:00+09:00:bodyFatPercentage",
        type: "bodyFatPercentage",
        value: 29.4,
        unit: "%",
        datetime: "2026-11-21T13:44:00+09:00",
      },
      {
        id: "body_composition:2026-11-21T13:44:00+09:00:leanBodyMass",
        type: "leanBodyMass",
        value: 62.8,
        unit: "kg",
        datetime: "2026-11-21T13:44:00+09:00",
      },
      {
        id: "body_composition:2026-11-21T13:44:00+09:00:bmi",
        type: "bmi",
        value: 31.5,
        unit: "count",
        datetime: "2026-11-21T13:44:00+09:00",
      },
    ]);
  });

  it("drops blank, zero, negative and out-of-range values", () => {
    const samples = appleHealthSamplesFromRows_(
      [
        {
          date: "2026-11-21",
          weight_kg: 0,
          bmi: -1,
          body_fat_percent: "",
          lean_mass_kg: 9999,
        },
        { date: "2026-11-22", weight_kg: true, body_fat_percent: 0.245 },
      ],
      "body_composition"
    );
    // 0.245% is below the 1% floor: a ratio stored by mistake is refused.
    expect(samples).toEqual([]);
    expect(appleHealthSamplesFromRows_(null, "x")).toEqual([]);
    expect(appleHealthSamplesFromRows_([null, "x"], "x")).toEqual([]);
  });
});

describe("buildAppleHealthSamples_", () => {
  // Withings rows live in body_composition now, next to the TANITA
  // rows; there is no separate Withings source anymore.
  const data = {
    body_composition: [
      { date: "2026-10-17", weight_kg: 91.5, measured_at: "2026-10-17T14:00:00+09:00" },
      { date: "2026-11-21", weight_kg: 88.9, measured_at: "2026-11-21T13:44:00+09:00" },
      { date: "2026-12-06", weight_kg: 89.8, bmi: 31.4, measured_at: "2026-12-06T20:56:00+09:00" },
    ],
  };

  it("sorts ascending and filters sent ids", () => {
    const all = buildAppleHealthSamples_(data, []).samples;
    expect(all.map((s) => s.datetime)).toEqual([
      "2026-10-17T14:00:00+09:00",
      "2026-11-21T13:44:00+09:00",
      "2026-12-06T20:56:00+09:00",
      "2026-12-06T20:56:00+09:00",
    ]);
    // A sent mark recorded under the old withings_measurements
    // prefix still suppresses the same sample under its new id.
    const filtered = buildAppleHealthSamples_(data, [
      "withings_measurements:2026-12-06T20:56:00+09:00:weight",
    ]).samples;
    expect(filtered.map((s) => s.id)).toEqual([
      "body_composition:2026-10-17T14:00:00+09:00:weight",
      "body_composition:2026-11-21T13:44:00+09:00:weight",
      "body_composition:2026-12-06T20:56:00+09:00:bmi",
    ]);
  });

  it("tolerates missing data and caps at 200", () => {
    expect(buildAppleHealthSamples_({ body_composition: [] }, [])).toEqual({ samples: [], remaining: 0 });
    const many = {
      body_composition: Array.from({ length: 250 }, (_, i) => ({
        measured_at: `2026-01-01T00:${String(i % 60).padStart(2, "0")}:00+09:00`,
        weight_kg: 90,
      })),
    };
    // Same-minute rows share an id; the cap still applies to the list.
    const capped = buildAppleHealthSamples_(many, []);
    expect(capped.samples.length).toBe(200);
    expect(capped.remaining).toBe(250);
  });

  it("finds the latest datetime", () => {
    expect(appleHealthLatestDatetime_(data)).toBe("2026-12-06T20:56:00+09:00");
    expect(appleHealthLatestDatetime_({})).toBe("");
  });
});

describe("parseAppleHealthMarkIds_", () => {
  it("parses, trims and dedupes ids; garbage yields none", () => {
    expect(parseAppleHealthMarkIds_('{"ids":["a"," a ","b",""]}')).toEqual(["a", "b"]);
    expect(parseAppleHealthMarkIds_('{"ids":"a"}')).toEqual(["a"]);
    expect(parseAppleHealthMarkIds_("not json")).toEqual([]);
    expect(parseAppleHealthMarkIds_("")).toEqual([]);
    expect(parseAppleHealthMarkIds_('{"ids":123}')).toEqual([]);
  });
});

describe("doGet/doPost action=apple_health", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    sheets.clear();
    delete scriptProperties.APPLE_HEALTH_TOKEN;
    sheets.set("body_composition", makeSheet(bodyRows.map((row) => [...row])));
  });

  it("fails closed without the token property or with a wrong token", () => {
    doGet({ parameter: { action: "apple_health", token: "anything" } });
    expect(lastJson()).toMatchObject({ ok: false, status: 401 });
    scriptProperties.APPLE_HEALTH_TOKEN = "expected-token";
    doGet({ parameter: { action: "apple_health", token: "wrong" } });
    expect(lastJson()).toMatchObject({ ok: false, status: 401 });
    doPost({
      parameter: { action: "apple_health", token: "wrong" },
      postData: { contents: '{"ids":["a"]}' },
    });
    expect(lastJson()).toMatchObject({ ok: false, status: 401 });
  });

  it("serves all history, then marks idempotently", () => {
    scriptProperties.APPLE_HEALTH_TOKEN = "expected-token";
    doGet({ parameter: { action: "apple_health", token: "expected-token" } });
    const first = lastJson();
    expect(first.samples).toHaveLength(8);
    expect(first.remaining).toBe(8);

    // GET again: nothing was marked by GET.
    doGet({ parameter: { action: "apple_health", token: "expected-token" } });
    expect(lastJson().samples).toHaveLength(8);

    // Mark one id twice and an unknown id: all ok, no duplicates stored.
    const weightId = first.samples.find((s) => s.type === "weight").id;
    for (const ids of [[weightId], [weightId, "unknown:id"]]) {
      doPost({
        parameter: { action: "apple_health", token: "expected-token" },
        postData: { contents: JSON.stringify({ ids }) },
      });
      expect(lastJson()).toEqual({ ok: true });
    }
    const sentRows = sheets.get("apple_health_sent").rows;
    expect(sentRows[0]).toEqual(["id", "marked_at"]);
    expect(sentRows.filter((row) => row[0] === weightId)).toHaveLength(1);

    doGet({ parameter: { action: "apple_health", token: "expected-token" } });
    expect(lastJson().samples).toHaveLength(7);
  });

  it("serves estimated sleep with start and end", () => {
    scriptProperties.APPLE_HEALTH_TOKEN = "expected-token";
    sheets.set("body_composition", makeSheet([["date", "weight_kg"]]));
    sheets.set("sleep_estimates", makeSheet([
      ["date", "sleep_start_est", "sleep_end_est", "duration_minutes_est"],
      ["2026-01-02", "22:30", "05:30", 420],
      ["2026-01-03", "bad", "05:30", 0],
      ["2026-01-04", "01:00", "00:30", 0],
    ]));
    doGet({ parameter: { action: "apple_health", token: "expected-token" } });
    expect(lastJson().samples).toEqual([{
      id: "sleep_estimates:2026-01-02:sleep",
      type: "sleep",
      value: 420,
      unit: "min",
      datetime: "2026-01-01T22:30:00+09:00",
      endDatetime: "2026-01-02T05:30:00+09:00",
    }]);
  });

  it("returns empty samples and rejects unknown POST actions", () => {
    scriptProperties.APPLE_HEALTH_TOKEN = "expected-token";
    sheets.set("body_composition", makeSheet([["date", "weight_kg"]]));
    doGet({ parameter: { action: "apple_health", token: "expected-token" } });
    expect(lastJson()).toEqual({ samples: [], remaining: 0 });
    doPost({ parameter: { action: "nope" }, postData: { contents: "{}" } });
    expect(lastJson()).toMatchObject({ ok: false, status: 404 });
  });
});

describe("blood pressure samples", () => {
  it("pairs systolic/diastolic and uses source time", () => {
    const rows=[
      {date:"2026-01-02",item:"最高血圧",value:"120",source:"測定票（9:05測定）"},
      {date:"2026-01-02",item:"最低血圧",value:"80",source:"測定票（9:05測定）"},
      {date:"2026-01-03",item:"最高血圧",value:"130",source:"健診"},
    ];
    expect(appleHealthBloodPressureSamplesFromRows_(rows)).toEqual([
      {id:"lab_results:2026-01-02T09:05:00+09:00:bloodPressure",type:"bloodPressure",value:120,diastolic:80,unit:"mmHg",datetime:"2026-01-02T09:05:00+09:00"},
    ]);
  });
});

describe("sleep intervals", () => {
  it("serves one sample per interval and suppresses dates sent in old form", () => {
    const row = {
      date: "2026-01-02", sleep_start_est: "22:30", sleep_end_est: "05:30",
      intervals: JSON.stringify([
        { start: "2026-01-01T22:30:00+09:00", end: "2026-01-02T01:30:00+09:00", minutes: 180 },
        { start: "2026-01-02T02:30:00+09:00", end: "2026-01-02T05:30:00+09:00", minutes: 180 },
        { start: "bad", end: "2026-01-02T06:30:00+09:00", minutes: 60 },
      ]),
    };
    const out = buildAppleHealthSamples_({ sleep_estimates: [row] }, []);
    expect(out.samples.map((s) => [s.id, s.value])).toEqual([
      ["sleep_estimates:2026-01-02:sleep:2026-01-01T22:30:00+09:00", 180],
      ["sleep_estimates:2026-01-02:sleep:2026-01-02T02:30:00+09:00", 180],
    ]);
    const sentOld = buildAppleHealthSamples_(
      { sleep_estimates: [row] }, ["sleep_estimates:2026-01-02:sleep"]);
    expect(sentOld.samples).toEqual([]);
  });
});
