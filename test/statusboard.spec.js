import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { buildStatusboardSummary_, doGet } from '../src/Code.js';

// All fixtures are dummy data (2030 dates, round weights).

describe('buildStatusboardSummary_', () => {
  it('returns the weight delta, measurement time, and latest estimated sleep', () => {
    const summary = buildStatusboardSummary_({
      body_composition: [
        { date: '2030-01-01', measured_at: '2030-01-01T07:30:00+09:00', weight_kg: 70.0 },
        { date: '2030-01-02', measured_at: '2030-01-02T07:30:00+09:00', weight_kg: 69.7 },
      ],
      sleep_estimates: [
        { date: '2030-01-01', duration_minutes_est: 420 },
        { date: '2030-01-02', duration_minutes_est: 390 },
      ],
      steps: [
        { date: '2030-01-01', steps: 12345, completeness: '完了' },
        { date: '2030-01-02', steps: 678, completeness: '途中（当日分）' },
      ],
    }, '2030-01-02');
    expect(summary).toEqual({
      ok: true,
      weightDeltaKg: -0.3,
      weightAsOf: '2030-01-02T07:30:00+09:00',
      sleepMinutes: 390,
      sleepAsOf: '2030-01-02',
      stepsPreviousDay: 12345,
      stepsAsOf: '2030-01-01',
    });
    // The weight itself is never part of the summary.
    expect(JSON.stringify(summary)).not.toContain('69.7');
    expect(JSON.stringify(summary)).not.toContain('70');
  });

  it('sorts measurements by time and ignores unusable rows', () => {
    const summary = buildStatusboardSummary_({
      body_composition: [
        { date: '2030-01-03', measured_at: '2030-01-03T07:00:00+09:00', weight_kg: '69.5' },
        { date: '2030-01-01', measured_at: '2030-01-01T07:00:00+09:00', weight_kg: 70.0 },
        { date: '2030-01-02', measured_at: '2030-01-02T07:00:00+09:00', weight_kg: null },
        { date: 'not-a-date', measured_at: 'not-a-date', weight_kg: 60.0 },
      ],
      sleep_estimates: [
        { date: '2030-01-03', duration_minutes_est: null },
        { date: '2030-01-02', duration_minutes_est: 405 },
        { date: '2030-02-30', duration_minutes_est: 600 },
      ],
    });
    expect(summary.weightDeltaKg).toBe(-0.5);
    expect(summary.weightAsOf).toBe('2030-01-03T07:00:00+09:00');
    expect(summary.sleepMinutes).toBe(405);
    expect(summary.sleepAsOf).toBe('2030-01-02');
  });

  it('does not treat a same-instant row as the previous measurement', () => {
    const summary = buildStatusboardSummary_({
      body_composition: [
        { date: '2030-01-01', measured_at: '2030-01-01T07:30:00+09:00', weight_kg: 70.0 },
        { date: '2030-01-02', measured_at: '2030-01-02T07:30:00+09:00', weight_kg: 69.8 },
        { date: '2030-01-02', measured_at: '2030-01-02T07:30:00+09:00', weight_kg: 69.9 },
      ],
      sleep_estimates: [],
    });
    expect(summary.weightDeltaKg).toBe(-0.1);
  });

  it('returns nulls when there is not enough data', () => {
    expect(buildStatusboardSummary_({})).toEqual({
      ok: true,
      weightDeltaKg: null,
      weightAsOf: null,
      sleepMinutes: null,
      sleepAsOf: null,
      stepsPreviousDay: null,
      stepsAsOf: null,
    });
    const oneMeasurement = buildStatusboardSummary_({
      body_composition: [
        { date: '2030-01-01', measured_at: '2030-01-01T07:30:00+09:00', weight_kg: 70.0 },
      ],
      sleep_estimates: [{ date: '2030-01-01', duration_minutes_est: 0 }],
    });
    expect(oneMeasurement.weightDeltaKg).toBeNull();
    expect(oneMeasurement.weightAsOf).toBe('2030-01-01T07:30:00+09:00');
    expect(oneMeasurement.sleepMinutes).toBeNull();
    expect(oneMeasurement.sleepAsOf).toBeNull();
  });

  it('normalizes weightAsOf to +09:00', () => {
    const summary = buildStatusboardSummary_({
      body_composition: [
        { date: '2030-01-01', measured_at: '2030-01-01T22:30:00Z', weight_kg: 70.0 },
        { date: '2030-01-02', measured_at: '2030-01-02T22:30:00Z', weight_kg: 70.2 },
      ],
      sleep_estimates: [],
    });
    expect(summary.weightDeltaKg).toBe(0.2);
    expect(summary.weightAsOf).toBe('2030-01-03T07:30:00+09:00');
  });
});

describe('buildStatusboardSummary_ previous-day steps', () => {
  it('skips today, partial, invalid and future rows', () => {
    const summary = buildStatusboardSummary_({
      steps: [
        { date: '2030-01-01', steps: 10000, completeness: '完了' },
        { date: '2030-01-02', steps: 11000, completeness: '完了' },
        { date: '2030-01-02', steps: 11111, completeness: '完了' },
        { date: '2030-01-03', steps: 500, completeness: '途中（当日分）' },
        { date: '2030-01-04', steps: 99999, completeness: '完了' },
        { date: 'not-a-date', steps: 1 },
        { date: '2030-01-02', steps: -5 },
        null,
      ],
    }, '2030-01-03');
    expect(summary.stepsPreviousDay).toBe(11111);
    expect(summary.stepsAsOf).toBe('2030-01-02');
  });

  it('returns null steps without a valid today key', () => {
    const summary = buildStatusboardSummary_({
      steps: [{ date: '2030-01-01', steps: 10000 }],
    }, 'junk');
    expect(summary.stepsPreviousDay).toBeNull();
    expect(summary.stepsAsOf).toBeNull();
  });
});

describe('doGet action=statusboard_summary', () => {
  const sheets = {
    body_composition: [
      ['date', 'measured_at', 'weight_kg'],
      ['2030-01-01', '2030-01-01T07:30:00+09:00', 70.0],
      ['2030-01-02', '2030-01-02T07:30:00+09:00', 69.7],
    ],
    sleep_estimates: [
      ['date', 'duration_minutes_est'],
      ['2030-01-02', 390],
    ],
    steps: [
      ['date', 'steps', 'completeness'],
      ['2030-01-01', 12345, '完了'],
    ],
  };
  let properties;

  const installMocks = () => {
    globalThis.PropertiesService = {
      getScriptProperties: () => ({
        getProperty: key => properties[key] || '',
      }),
    };
    globalThis.CacheService = {
      getScriptCache: () => {
        throw new Error('no cache in tests');
      },
    };
    globalThis.SpreadsheetApp = {
      openById: () => ({
        getSheetByName: name =>
          sheets[name]
            ? {
                getDataRange: () => ({
                  // Fresh copy: sheetValuesToObjects shifts the header off.
                  getValues: () => sheets[name].map(row => [...row]),
                }),
              }
            : null,
      }),
    };
    globalThis.ContentService = {
      MimeType: { JSON: 'application/json', JAVASCRIPT: 'text/javascript' },
      createTextOutput: () => ({
        content: '',
        setMimeType() {},
        setContent(content) {
          this.content = content;
        },
      }),
    };
  };

  beforeEach(() => {
    properties = { STATUSBOARD_TOKEN: 'dummy-statusboard-token' };
    installMocks();
  });

  afterEach(() => {
    delete globalThis.PropertiesService;
    delete globalThis.CacheService;
    delete globalThis.SpreadsheetApp;
    delete globalThis.ContentService;
  });

  const get = parameter => JSON.parse(doGet({ parameter }).content);

  it('serves the summary with the dedicated token', () => {
    expect(
      get({ action: 'statusboard_summary', token: 'dummy-statusboard-token' })
    ).toEqual({
      ok: true,
      weightDeltaKg: -0.3,
      weightAsOf: '2030-01-02T07:30:00+09:00',
      sleepMinutes: 390,
      sleepAsOf: '2030-01-02',
      stepsPreviousDay: 12345,
      stepsAsOf: '2030-01-01',
    });
  });

  it('fails closed with only {ok:false} on a wrong or missing token', () => {
    expect(get({ action: 'statusboard_summary', token: 'wrong' })).toEqual({ ok: false });
    expect(get({ action: 'statusboard_summary' })).toEqual({ ok: false });
  });

  it('fails closed while STATUSBOARD_TOKEN is unset', () => {
    properties = {};
    expect(get({ action: 'statusboard_summary', token: 'anything' })).toEqual({
      ok: false,
    });
    expect(get({ action: 'statusboard_summary', token: '' })).toEqual({ ok: false });
  });

  it('does not accept an owner/share session in place of the token', () => {
    expect(
      get({ action: 'statusboard_summary', session_token: 'dummy-statusboard-token' })
    ).toEqual({ ok: false });
    expect(
      get({ action: 'statusboard_summary', share_token: 'dummy-statusboard-token' })
    ).toEqual({ ok: false });
  });
});
