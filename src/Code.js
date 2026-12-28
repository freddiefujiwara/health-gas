const SPREADSHEET_ID = '1a80iQ8kgQ2mZaVPfxIfIpAn8ugyKkx0coNZa50vKR5A';

// Environment separation (staging): when the SPREADSHEET_ID script
// property is set, it wins over the built-in production ID above, so a
// standalone staging project can serve a dummy-data copy of the
// spreadsheet. When the property is unset, behavior is unchanged.

// Sheets exposed by the API. The first row of each sheet is used as keys.
// period_summaries is not a sheet read: it is computed from
// daily_nutrition on every request (see computePeriodSummaries_).
const SHEET_NAMES = [
  "overview",
  "daily_nutrition",
  "steps",
  "meals",
  "body_composition",
  "body_segments",
  "goals_settings",
  "data_dictionary",
  "lab_results",
  "cpap_reports",
  "medications",
  "chat_activity",
  "chat_activity_hours",
  "chat_activity_daily_hours",
  "sleep_estimates",
  "work_hours",
  "home_hours",
  "home_segments",
  "work_segments",
];

const getSpreadsheet = () =>
  SpreadsheetApp.openById(getScriptProperty_('SPREADSHEET_ID') || SPREADSHEET_ID);

// --- UrlFetch consumption metering ---
// Counts UrlFetchApp calls per Pacific-Time day (the daily UrlFetch
// quota resets at midnight Pacific Time) in script properties under
// urlfetch_count_YYYY-MM-DD, keeping the most recent 14 days. Read
// back via action=urlfetch_stats (owner authentication, or the
// dedicated URLFETCH_STATS_TOKEN). Metering is best-effort: a failure
// here must never break the main flow, and it uses no UrlFetch itself.
export const URLFETCH_COUNT_PREFIX_ = 'urlfetch_count_';

export const urlFetchPacificDate_ = (nowMs) => {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: 'America/Los_Angeles',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).formatToParts(new Date(nowMs));
  const byType = {};
  parts.forEach((part) => { byType[part.type] = part.value; });
  return `${byType.year}-${byType.month}-${byType.day}`;
};

// Counts are buffered in execution memory and written to script
// properties only on flush: when 50 or more are pending, when the
// next fetch happens 10+ seconds after the first pending count and
// 20 or more are pending, when stats are read (any pending count),
// and at the exit of the main entry points (doGet/doPost and the
// main triggers) when 20 or more are pending. Below 20 pending at
// exit (or on the 10-second check) the counts are discarded without
// touching properties, so a one-fetch execution does no property
// read/write at all. Metering is therefore best-effort and
// under-counts small executions; it must never break the main flow.
// A flush is one getProperty + one setProperty per pending day
// (normally one day), held under the script lock so concurrent
// executions cannot overwrite each other's increments.
let urlFetchPending_ = {};
let urlFetchPendingTotal_ = 0;
let urlFetchPendingSinceMs_ = 0;
let urlFetchPrunedDate_ = '';

// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
const URLFETCH_FLUSH_MIN_PENDING_ = 1;

const discardUrlFetchPending_ = () => {
  urlFetchPending_ = {};
  urlFetchPendingTotal_ = 0;
  urlFetchPendingSinceMs_ = 0;
};

export const flushUrlFetchCount_ = () => {
  let lock = null;
  let lockAcquired = false;
  try {
    if (!urlFetchPendingTotal_) return true;
    if (typeof PropertiesService === 'undefined' || !PropertiesService.getScriptProperties) return false;
    // Serialize the get+set below under the script lock so concurrent
    // executions cannot read the same current value and overwrite
    // each other's increments. If this execution already holds the
    // script lock, the flush is already serialized and must not
    // release the outer lock. If the lock cannot be obtained
    // quickly, discard the pending counts (best-effort under-count)
    // rather than block the main flow or write unlocked. Where
    // LockService is unavailable (tests, other environments), flush
    // without it instead of breaking.
    try {
      if (typeof LockService !== 'undefined' && LockService && LockService.getScriptLock) {
        lock = LockService.getScriptLock();
      }
    } catch (err) { lock = null; }
    if (lock && typeof lock.tryLock === 'function') {
      let alreadyHeld = false;
      try {
        alreadyHeld = typeof lock.hasLock === 'function' && lock.hasLock();
      } catch (err) { alreadyHeld = false; }
      if (!alreadyHeld) {
        let obtained = false;
        try { obtained = lock.tryLock(1000); } catch (err) { obtained = false; }
        if (!obtained) {
          discardUrlFetchPending_();
          return false;
        }
        lockAcquired = true;
      }
    }
    const properties = PropertiesService.getScriptProperties();
    Object.keys(urlFetchPending_).sort().forEach((date) => {
      const key = 'urlfetch_count_' + date;
      const current = parseInt(properties.getProperty(key) || '0', 10);
      properties.setProperty(key, String((Number.isNaN(current) ? 0 : current) + urlFetchPending_[date]));
      urlFetchPendingTotal_ -= urlFetchPending_[date];
      delete urlFetchPending_[date];
    });
    if (!urlFetchPendingTotal_) urlFetchPendingSinceMs_ = 0;
    // Prune keys older than the most recent 14 days (today + 13),
    // at most once per Pacific day per execution.
    const today = urlFetchPacificDate_(Date.now());
    if (urlFetchPrunedDate_ !== today && properties.getProperties && properties.deleteProperty) {
      urlFetchPrunedDate_ = today;
      const cutoffMs = Date.parse(`${today}T00:00:00Z`) - 13 * 24 * 60 * 60 * 1000;
      Object.keys(properties.getProperties() || {}).forEach((k) => {
        const match = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
        if (match && Date.parse(`${match[1]}T00:00:00Z`) < cutoffMs) {
          properties.deleteProperty(k);
        }
      });
    }
    return !urlFetchPendingTotal_;
  } catch (err) { /* metering must never break the main flow */ return false; } finally {
    if (lockAcquired && lock && typeof lock.releaseLock === 'function') {
      try { lock.releaseLock(); } catch (err) { /* ignore */ }
    }
  }
};

// Entry-point exit flush: only write properties when at least 20
// counts are pending. Smaller pending counts are discarded, so a
// one-fetch execution does no property read/write at all; metering
// is best-effort and under-counts such small executions.
export const flushUrlFetchCountAtExit_ = () => {
  if (urlFetchPendingTotal_ < URLFETCH_FLUSH_MIN_PENDING_) {
    discardUrlFetchPending_();
    return true;
  }
  return flushUrlFetchCount_();
};

export const meterUrlFetch_ = (count) => {
  try {
    const n = Math.floor(Number(count));
    if (!Number.isFinite(n) || n < 1) return;
    const nowMs = Date.now();
    if (urlFetchPendingTotal_ >= URLFETCH_FLUSH_MIN_PENDING_ && urlFetchPendingSinceMs_
      && nowMs - urlFetchPendingSinceMs_ >= 10000
      && !flushUrlFetchCount_()) {
      // Back off after a failed flush instead of retrying the
      // property write on every following fetch.
      urlFetchPendingSinceMs_ = nowMs;
    }
    if (!urlFetchPendingTotal_) urlFetchPendingSinceMs_ = nowMs;
    const date = urlFetchPacificDate_(nowMs);
    urlFetchPending_[date] = (urlFetchPending_[date] || 0) + n;
    urlFetchPendingTotal_ += n;
    if (urlFetchPendingTotal_ >= 50) flushUrlFetchCount_();
  } catch (err) { /* metering must never break the main flow */ }
};

export const urlFetchStats_ = () => {
  flushUrlFetchCount_();
  const counts = {};
  try {
    if (typeof PropertiesService === 'undefined' || !PropertiesService.getScriptProperties) return counts;
    const all = PropertiesService.getScriptProperties().getProperties() || {};
    Object.keys(all).sort().forEach((k) => {
      const match = k.match(/^urlfetch_count_(\d{4}-\d{2}-\d{2})$/);
      if (match) {
        const n = parseInt(all[k], 10);
        counts[match[1]] = Number.isNaN(n) ? 0 : n;
      }
    });
  } catch (err) { /* return whatever was collected */ }
  return counts;
};

export const fetchMetered_ = (...args) => {
  meterUrlFetch_(1);
  return UrlFetchApp.fetch(...args);
};

// --- Temporary share sessions (doctor viewing links) ---
// A logged-in owner can issue a URL token that grants read-only access for
// SHARE_TTL_SECONDS without a Google account. Sessions are stored in a
// dedicated sheet (token hashes only, never raw tokens), which doubles as
// an audit log. This sheet is NOT part of SHEET_NAMES and is never exposed.

const SHARE_SHEET_NAME = 'share_sessions';
// One month, so the owner can hand the doctor a link well before a visit.
const SHARE_TTL_SECONDS = 30 * 24 * 60 * 60;
const SHARE_HEADERS = [
  'token_hash',
  'issued_at',
  'expires_at',
  'revoked_at',
  'access_count',
  'last_accessed_at',
];

const getSessionSheet_ = sheetName => {
  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
    sheet.appendRow(SHARE_HEADERS);
  }
  return sheet;
};

const hashShareToken_ = token =>
  Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token))
    .map(byte => ((byte % 256) + 256) % 256)
    .map(byte => byte.toString(16).padStart(2, '0'))
    .join('');

const readSessionRows_ = sheetName => {
  const sheet = getSessionSheet_(sheetName);
  const values = sheet.getDataRange().getValues();
  return { sheet, values };
};

const shareCellIso_ = value => {
  if (!value) {
    return '';
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value);
};

const revokeActiveSessions_ = (sheetName, nowIso) => {
  const { sheet, values } = readSessionRows_(sheetName);
  values.forEach((row, index) => {
    if (index === 0) {
      return;
    }
    const revokedAt = shareCellIso_(row[3]);
    const expiresAt = shareCellIso_(row[2]);
    if (!revokedAt && expiresAt && expiresAt > nowIso) {
      sheet.getRange(index + 1, 4).setValue(nowIso);
    }
  });
};

const revokeActiveShareSessions_ = nowIso =>
  revokeActiveSessions_(SHARE_SHEET_NAME, nowIso);

const issueSession_ = (sheetName, tokenKey, { revokePrevious = true } = {}) => {
  const now = new Date();
  const nowIso = now.toISOString();
  const expiresIso = new Date(now.getTime() + SHARE_TTL_SECONDS * 1000).toISOString();
  if (revokePrevious) {
    revokeActiveSessions_(sheetName, nowIso);
  }
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  getSessionSheet_(sheetName).appendRow([hashShareToken_(token), nowIso, expiresIso, '', 0, '']);
  return {
    [tokenKey]: token,
    issued_at: nowIso,
    expires_at: expiresIso,
    ttl_seconds: SHARE_TTL_SECONDS,
  };
};

const issueShareSession_ = () => issueSession_(SHARE_SHEET_NAME, 'share_token');

const revokeShareSession_ = () => {
  revokeActiveShareSessions_(new Date().toISOString());
  return { revoked: true };
};

const validateSessionToken_ = (sheetName, token) => {
  if (!token) {
    return null;
  }
  const hash = hashShareToken_(token);
  const { sheet, values } = readSessionRows_(sheetName);
  const nowIso = new Date().toISOString();
  for (let index = 1; index < values.length; index += 1) {
    const row = values[index];
    if (row[0] !== hash) {
      continue;
    }
    if (shareCellIso_(row[3])) {
      return null;
    }
    const expiresAt = shareCellIso_(row[2]);
    if (!expiresAt || expiresAt <= nowIso) {
      return null;
    }
    sheet.getRange(index + 1, 5).setValue(Number(row[4] || 0) + 1);
    sheet.getRange(index + 1, 6).setValue(nowIso);
    return { expires_at: expiresAt };
  }
  return null;
};

const validateShareToken_ = token => validateSessionToken_(SHARE_SHEET_NAME, token);

// --- Owner sessions (long-lived sign-in) ---
// Google ID tokens expire after about an hour, which used to drop the
// owner back at the sign-in gate. After a Google sign-in the frontend
// exchanges the ID token for one of these 30-day owner sessions (same
// storage scheme as share sessions, separate sheet) and uses it for all
// later calls. Owner sessions coexist across devices: issuing a new one
// does NOT revoke the others (unlike share links, where reissuing must
// invalidate the old link). The frontend revokes its own session on
// logout.

const OWNER_SHEET_NAME = 'owner_sessions';

const issueOwnerSession_ = () =>
  issueSession_(OWNER_SHEET_NAME, 'session_token', { revokePrevious: false });

const validateOwnerToken_ = token => validateSessionToken_(OWNER_SHEET_NAME, token);

const revokeOwnerSession_ = token => {
  if (token) {
    const hash = hashShareToken_(token);
    const { sheet, values } = readSessionRows_(OWNER_SHEET_NAME);
    const nowIso = new Date().toISOString();
    values.forEach((row, index) => {
      if (index > 0 && row[0] === hash && !shareCellIso_(row[3])) {
        sheet.getRange(index + 1, 4).setValue(nowIso);
      }
    });
  }
  return { revoked: true };
};

// --- Authentication (same scheme as asset-gas) ---
// Script Properties required:
//   AVAILABLE_GMAILS: comma-separated emails allowed to read the data
//   GOOGLE_OAUTH_CLIENT_ID: OAuth client ID used to verify ID tokens
//   GOOGLE_JWKS_JSON (optional): cached Google signing keys (JWKS);
//     ID tokens are verified locally against these keys (then the
//     embedded snapshot), so sign-in spends no UrlFetch unless an
//     unknown kid forces a one-time JWKS refresh.

const getScriptProperties_ = () => {
  if (typeof PropertiesService === 'undefined' || !PropertiesService.getScriptProperties) {
    return null;
  }
  return PropertiesService.getScriptProperties();
};

const getScriptProperty_ = key => {
  const properties = getScriptProperties_();
  if (!properties || !properties.getProperty) {
    return '';
  }
  return properties.getProperty(key) || '';
};

const extractIdToken_ = e => {
  const headers = (e && e.headers) || {};
  const auth = headers.Authorization || headers.authorization || '';
  const bearerMatch = String(auth).match(/^Bearer\s+(.+)$/i);
  if (bearerMatch) {
    return bearerMatch[1];
  }
  return (e && e.parameter && e.parameter.id_token) || '';
};

const getAllowedEmails_ = () =>
  getScriptProperty_('AVAILABLE_GMAILS')
    .split(',')
    .map(value => value.trim().toLowerCase())
    .filter(Boolean);

// --- Google ID token (JWT) local verification ---
// Google recommends verifying ID tokens locally with its published
// keys instead of calling tokeninfo on every sign-in (tokeninfo is
// a debugging aid). Doing so also keeps sign-in working while the
// account-wide UrlFetch quota is exhausted: the keys come from the
// GOOGLE_JWKS_JSON script property (about 1 KB), then from the
// embedded snapshot below, and UrlFetch is spent only when a token
// arrives with an unknown kid (key rotation), in which case the
// fresh JWKS is fetched once and saved back to the property. If
// that fetch fails, verification fails closed; there is no
// tokeninfo fallback.
const GOOGLE_JWKS_URL_ = 'https://www.googleapis.com/oauth2/v3/certs';
const GOOGLE_ISSUERS_ = ['accounts.google.com', 'https://accounts.google.com'];
// Public keys only (fetched 2026-12-28 JST), so a fresh deploy can
// verify sign-ins before GOOGLE_JWKS_JSON is seeded and even while
// UrlFetch is exhausted. Rotation is handled by the fetch above.
const EMBEDDED_GOOGLE_JWKS_ = {
  keys: [
    {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: 'pIpnzA2ezyEERJSxiqpLBmMeIqATH-V6iuBtKIibXEyYovujrx8niqTeO6RIyXT6uDUUv0V2kJ8V_iWYFxzXY1BqK9IfcAmjg0XUDoyTVkoyLsF0gj299LH-zw5vCvy8jmamFIZKAbKcQ5hpHvSittM1vl-6vVL-i2GxyGbMA9aY6Hq15NylS1t7ELTYfQimlnvxcb7_DM0cuS5U1SfbCZMCpKhh0nrSlYds240oxpCJOV2rBahs_Ea5c7tezS1nwVC9W_E-bR9TF6BHkC_fv-E8DcWfkI_6geaJzBhINNxBfjx-w1-WUp2Jz3YYFWEfeQjxMqu-Fg6cGxwk7V16uQ',
    },
    {
      kid: '9e7b714e8bfb4ef03bac2570eb322bfb7d686ee9',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: '7O_xgke58DhpSDJRmIMm-u4fcgxyybcqhkKLHesjVvRuhcxYWFUDkb4elTCgEZGH35JXHK0BDZzA1IDuNdum6wnHFC9emCtE0j781ZPVdpK40qBB_tCk05iJrBaeL92Ep4AznwgCUI0ETQkZHnRcHDn2u-XDlABu1a9nfi3ZNL-JYZEBioielRWvIST64Q7EADp8VglvLQTTNcIYXYSoySBlI4YLipMwJYlw49Skac2IunodvJB6z8Z8VcZKvM87uC00CZMfi6ZuIN7Qjval66BIgamM4sJ6W6aUHDFfCiDOuEQtsXo5ItWg70fItLeTpss1_pJdxkM0nzfx6ccmQQ',
    },
  ],
};

const base64UrlDecode_ = (text) => {
  if (!/^[A-Za-z0-9_-]*$/.test(text) || text.length % 4 === 1) return null;
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
  const bytes = [];
  let buffer = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i++) {
    buffer = (buffer << 6) | alphabet.indexOf(text[i]);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      bytes.push((buffer >> bits) & 0xff);
    }
  }
  return bytes;
};

const decodeJwtJson_ = (part) => {
  const bytes = base64UrlDecode_(part);
  if (!bytes) return null;
  try {
    const escaped = bytes
      .map((byte) => '%' + ('0' + byte.toString(16)).slice(-2))
      .join('');
    const parsed = JSON.parse(decodeURIComponent(escaped));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
};

const parseJwks_ = (raw) => {
  let parsed = raw;
  if (typeof raw === 'string') {
    try {
      parsed = JSON.parse(raw);
    } catch (err) {
      return [];
    }
  }
  const keys = parsed && Array.isArray(parsed.keys) ? parsed.keys : [];
  return keys.filter((key) => key
    && key.kty === 'RSA'
    && (key.use === undefined || key.use === 'sig')
    && (key.alg === undefined || key.alg === 'RS256')
    && typeof key.kid === 'string' && key.kid
    && typeof key.n === 'string' && key.n
    && typeof key.e === 'string' && key.e);
};

const findJwk_ = (keys, kid) => {
  return keys.find((key) => key.kid === kid) || null;
};

const googleSigningKey_ = (kid) => {
  const props = getScriptProperties_();
  const stored = findJwk_(parseJwks_(props.getProperty('GOOGLE_JWKS_JSON')), kid);
  if (stored) return stored;
  const embedded = findJwk_(parseJwks_(EMBEDDED_GOOGLE_JWKS_), kid);
  if (embedded) return embedded;
  // Unknown kid: the keys have rotated. Fetch the current JWKS
  // once (the only UrlFetch this verification ever spends) and
  // cache it in the script property for later sign-ins.
  try {
    const res = fetchMetered_(GOOGLE_JWKS_URL_, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const text = res.getContentText();
    const keys = parseJwks_(text);
    if (!keys.length) return null;
    props.setProperty('GOOGLE_JWKS_JSON', text);
    return findJwk_(keys, kid);
  } catch (err) {
    return null;
  }
};

const bytesToBigInt_ = (bytes) => {
  let value = BigInt(0);
  for (const byte of bytes) value = value * BigInt(256) + BigInt(byte);
  return value;
};

const bigIntToBytes_ = (value, length) => {
  const bytes = new Array(length).fill(0);
  let rest = value;
  for (let i = length - 1; i >= 0; i--) {
    bytes[i] = Number(rest % BigInt(256));
    rest /= BigInt(256);
  }
  return bytes;
};

const modPow_ = (base, exponent, modulus) => {
  let result = BigInt(1);
  let factor = base % modulus;
  let exp = exponent;
  while (exp > BigInt(0)) {
    if (exp % BigInt(2) === BigInt(1)) result = (result * factor) % modulus;
    factor = (factor * factor) % modulus;
    exp /= BigInt(2);
  }
  return result;
};

// RS256 = RSASSA-PKCS1-v1_5 with SHA-256. The expected encoded
// message is built in full and compared byte for byte, so padding
// tricks have nowhere to hide.
const SHA256_DIGEST_INFO_PREFIX_ = [
  0x30, 0x31, 0x30, 0x0d, 0x06, 0x09, 0x60, 0x86, 0x48, 0x01,
  0x65, 0x03, 0x04, 0x02, 0x01, 0x05, 0x00, 0x04, 0x20,
];

const verifyRs256_ = (signingInput, signature, key) => {
  const modulusBytes = base64UrlDecode_(key.n);
  const exponentBytes = base64UrlDecode_(key.e);
  if (!modulusBytes || !exponentBytes) return false;
  if (signature.length !== modulusBytes.length) return false;
  const modulus = bytesToBigInt_(modulusBytes);
  const exponent = bytesToBigInt_(exponentBytes);
  const signatureValue = bytesToBigInt_(signature);
  if (modulus <= BigInt(0) || exponent <= BigInt(0) || signatureValue >= modulus) {
    return false;
  }
  const encoded = bigIntToBytes_(
    modPow_(signatureValue, exponent, modulus),
    modulusBytes.length,
  );
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    signingInput,
    Utilities.Charset.UTF_8,
  ).map((byte) => byte & 0xff);
  const tail = SHA256_DIGEST_INFO_PREFIX_.concat(digest);
  const paddingLength = modulusBytes.length - tail.length - 3;
  if (paddingLength < 8) return false;
  const expected = [0x00, 0x01]
    .concat(new Array(paddingLength).fill(0xff))
    .concat([0x00], tail);
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= encoded[i] ^ expected[i];
  return diff === 0;
};

const verifyGoogleIdTokenOrThrow_ = (idToken) => {
  if (!idToken) {
    throw new Error('missing id token');
  }
  const oauthClientId = getScriptProperty_('GOOGLE_OAUTH_CLIENT_ID');
  if (!oauthClientId) {
    throw new Error('missing GOOGLE_OAUTH_CLIENT_ID');
  }
  const parts = typeof idToken === 'string' ? idToken.split('.') : [];
  const header = parts.length === 3 ? decodeJwtJson_(parts[0]) : null;
  const payload = parts.length === 3 ? decodeJwtJson_(parts[1]) : null;
  const signature = parts.length === 3 ? base64UrlDecode_(parts[2]) : null;
  if (!header || !payload || !signature || !signature.length) {
    throw new Error('token verification failed');
  }
  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    throw new Error('token verification failed');
  }
  if (!GOOGLE_ISSUERS_.includes(payload.iss)) {
    throw new Error('invalid iss');
  }
  if (payload.aud !== oauthClientId) {
    throw new Error('invalid aud');
  }
  const nowSeconds = Math.floor(Date.now() / 1000);
  if (typeof payload.exp !== 'number' || payload.exp <= nowSeconds - 60) {
    throw new Error('token expired');
  }
  if (payload.nbf !== undefined
    && (typeof payload.nbf !== 'number' || payload.nbf > nowSeconds + 60)) {
    throw new Error('token verification failed');
  }
  if (payload.iat !== undefined
    && (typeof payload.iat !== 'number' || payload.iat > nowSeconds + 300)) {
    throw new Error('token verification failed');
  }
  if (payload.email_verified !== true && payload.email_verified !== 'true') {
    throw new Error('email not verified');
  }
  const email = typeof payload.email === 'string' ? payload.email.toLowerCase() : '';
  if (!email) {
    throw new Error('missing email');
  }
  if (!getAllowedEmails_().includes(email)) {
    throw new Error('forbidden email');
  }
  const key = googleSigningKey_(header.kid);
  if (!key || !verifyRs256_(parts[0] + '.' + parts[1], signature, key)) {
    throw new Error('token verification failed');
  }
  return { email, sub: payload.sub };
};


// Owner proof for owner-only actions: a valid Google ID token, or a
// live owner session token (the post-sign-in steady state).
const requireOwnerAuth_ = e => {
  const params = (e && e.parameter) || {};
  if (params.session_token && validateOwnerToken_(params.session_token)) {
    return;
  }
  verifyGoogleIdTokenOrThrow_(extractIdToken_(e));
};

// The UrlFetch counts also have a dedicated stats-only token
// (URLFETCH_STATS_TOKEN script property, same pattern as ai-gas):
// a collector holding only that token can read
// action=urlfetch_stats without a live owner session / ID token,
// and the token opens nothing else. It fails closed while the
// property is unset or empty; owner authentication keeps working
// as before, and share tokens still do not qualify.
const urlFetchStatsTokenMatches_ = token => {
  const expected = getScriptProperty_('URLFETCH_STATS_TOKEN');
  if (!expected || typeof token !== 'string' ||
      token.length !== expected.length) {
    return false;
  }
  let diff = 0;
  for (let i = 0; i < expected.length; i += 1) {
    diff |= token.charCodeAt(i) ^ expected.charCodeAt(i);
  }
  return diff === 0;
};

const getSheet = name => getSpreadsheet().getSheetByName(name);

// Sheets stores a time-only cell (e.g. "08:11" written by the
// work/home hours upserts) as a Date on its epoch day, 1899-12-30.
// Those cells are exposed as "HH:mm", not as a full timestamp on a
// meaningless date.
export const isTimeOnlyDate_ = value =>
  value instanceof Date &&
  value.getFullYear() === 1899 &&
  value.getMonth() === 11 &&
  value.getDate() === 30;

// Helper to convert 2D array from a sheet to an array of objects
const sheetValuesToObjects = values => {
  const headers = values.shift();
  return values
    .filter(row => Array.isArray(row) && row.some(cell => cell !== '' && cell !== null))
    .map(row =>
      headers.reduce((obj, header, index) => {
        const value = row[index];
        if (value instanceof Date) {
          obj[header] = isTimeOnlyDate_(value)
            ? Utilities.formatDate(value, 'Asia/Tokyo', 'HH:mm')
            : Utilities.formatDate(value, 'Asia/Tokyo', "yyyy-MM-dd'T'HH:mm:ssXXX");
        } else {
          obj[header] = value === '' || value === undefined ? null : value;
        }
        return obj;
      }, {})
    );
};

// --- Sheet read cache (CacheService) ---
// Reading every sheet from the spreadsheet takes several seconds, while
// the data changes only a few times a day. Converted rows are cached as
// JSON for a few minutes; values are chunked because CacheService caps a
// single value at 100KB. The cache is best-effort: any failure falls back
// to a direct sheet read.
const SHEET_CACHE_TTL_SECONDS = 300;
const SHEET_CACHE_CHUNK_SIZE = 90000;

const readSheetObjects_ = name => {
  const cacheKey = `sheetcache:${name}`;
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(`${cacheKey}:count`) || 0);
    if (count > 0) {
      const keys = [];
      for (let i = 0; i < count; i += 1) {
        keys.push(`${cacheKey}:${i}`);
      }
      const chunks = cache.getAll(keys);
      const joined = keys.map(key => chunks[key] || '').join('');
      if (joined) {
        return JSON.parse(joined);
      }
    }
  } catch (error) {
    // Cache unavailable or stale chunks: read the sheet directly.
  }
  const sheet = getSheet(name);
  if (!sheet) {
    return null;
  }
  const objects = sheetValuesToObjects(sheet.getDataRange().getValues());
  try {
    const json = JSON.stringify(objects);
    const entries = {};
    let count = 0;
    for (let i = 0; i < json.length; i += SHEET_CACHE_CHUNK_SIZE) {
      entries[`${cacheKey}:${count}`] = json.slice(i, i + SHEET_CACHE_CHUNK_SIZE);
      count += 1;
    }
    entries[`${cacheKey}:count`] = String(count);
    CacheService.getScriptCache().putAll(entries, SHEET_CACHE_TTL_SECONDS);
  } catch (error) {
    // Cache is best-effort.
  }
  return objects;
};

// --- Assembled payload cache -------------------------------------------
// Even with every sheet cached, a full-payload request still walks all
// sheets, parses each cached sheet JSON and recomputes period_summaries,
// which takes seconds. The assembled payload is therefore cached as one
// chunked JSON string and refreshed by a time trigger every few minutes,
// so dashboard opens are normally served from this single cache read.
// The caller-specific _share field is attached per request and is never
// part of the cached payload.
const PAYLOAD_CACHE_TTL_SECONDS = 600;
const PAYLOAD_CACHE_KEY = 'payloadcache:full';

const readCachedPayload_ = cacheKey => {
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(`${cacheKey}:count`) || 0);
    if (count <= 0) {
      return null;
    }
    const keys = [];
    for (let i = 0; i < count; i += 1) {
      keys.push(`${cacheKey}:${i}`);
    }
    const chunks = cache.getAll(keys);
    const joined = keys.map(key => chunks[key] || '').join('');
    return joined ? JSON.parse(joined) : null;
  } catch (error) {
    // Cache unavailable or corrupted: the caller rebuilds the payload.
    return null;
  }
};

const buildPayload_ = () => {
  const data = {};
  SHEET_NAMES.forEach(name => {
    const objects = readSheetObjects_(name);
    if (objects) {
      data[name] = objects;
    }
  });
  data.period_summaries = computePeriodSummaries_(data.daily_nutrition || []);
  return data;
};

const writeCachedPayload_ = (data, cacheKey) => {
  try {
    const json = JSON.stringify(data);
    const entries = {};
    let count = 0;
    for (let i = 0; i < json.length; i += SHEET_CACHE_CHUNK_SIZE) {
      entries[`${cacheKey}:${count}`] = json.slice(i, i + SHEET_CACHE_CHUNK_SIZE);
      count += 1;
    }
    entries[`${cacheKey}:count`] = String(count);
    CacheService.getScriptCache().putAll(entries, PAYLOAD_CACHE_TTL_SECONDS);
  } catch (error) {
    // Cache is best-effort.
  }
};

const readPayload_ = () => {
  const cached = readCachedPayload_(PAYLOAD_CACHE_KEY);
  if (cached) {
    return cached;
  }
  const data = buildPayload_();
  writeCachedPayload_(data, PAYLOAD_CACHE_KEY);
  return data;
};

// Drops a chunked cache entry (a sheet cache or an assembled payload
// cache) after a write, so the next read rebuilds from the sheet.
// Readers gate on the :count key, so removing it is what invalidates;
// the chunks are removed too when the count is sane. Best-effort, like
// every other cache access here.
const invalidateCachedJson_ = cacheKey => {
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get(`${cacheKey}:count`) || 0);
    const keys = [`${cacheKey}:count`];
    if (Number.isInteger(count) && count > 0 && count <= 10000) {
      for (let i = 0; i < count; i += 1) {
        keys.push(`${cacheKey}:${i}`);
      }
    }
    cache.removeAll(keys);
  } catch (error) {
    // Cache is best-effort; the entry expires on its own.
  }
};

// --- Activity-scope payload ----------------------------------------------
// The activity page does not need the lab results, body composition or
// nutrition sheets, so it gets its own smaller payload. The hourly rows
// grow by 24 rows a day forever, so only a recent window of them is
// sent; per-date late-night totals for the whole history ride along in
// late_night_by_date so older days keep their late-night figures.
const ACTIVITY_PAYLOAD_CACHE_KEY = 'payloadcache:activity';
const ACTIVITY_SHEET_NAMES = [
  'chat_activity',
  'chat_activity_hours',
  'chat_activity_daily_hours',
  'sleep_estimates',
  'work_hours',
  'home_hours',
  'home_segments',
  'work_segments',
];
const ACTIVITY_DAILY_HOURS_WINDOW_DAYS = 62;
const LATE_NIGHT_HOURS_ = [23, 0, 1, 2, 3, 4];

const computeLateNightByDate_ = dailyRows => {
  const totals = new Map();
  for (const row of dailyRows || []) {
    if (!row || !row.date || !LATE_NIGHT_HOURS_.includes(Number(row.hour))) {
      continue;
    }
    const minutes = Number(row.engaged_minutes_est);
    if (!Number.isFinite(minutes)) {
      continue;
    }
    const dateKey = String(row.date).slice(0, 10);
    totals.set(dateKey, (totals.get(dateKey) || 0) + minutes);
  }
  return [...totals.entries()]
    .sort((a, b) => (a[0] < b[0] ? -1 : 1))
    .map(([date, minutes]) => ({ date, late_night_minutes: minutes }));
};

const windowDailyHours_ = rows => {
  if (!rows || rows.length === 0) {
    return [];
  }
  let latest = '';
  for (const row of rows) {
    const dateKey = String(row.date).slice(0, 10);
    if (dateKey > latest) {
      latest = dateKey;
    }
  }
  const cutoff = addDays_(latest, -(ACTIVITY_DAILY_HOURS_WINDOW_DAYS - 1));
  return rows.filter(row => String(row.date).slice(0, 10) >= cutoff);
};

const buildActivityPayload_ = () => {
  const data = {};
  ACTIVITY_SHEET_NAMES.forEach(name => {
    const objects = readSheetObjects_(name);
    if (objects) {
      data[name] = objects;
    }
  });
  const dailyRows = data.chat_activity_daily_hours || [];
  data.late_night_by_date = computeLateNightByDate_(dailyRows);
  data.chat_activity_daily_hours = windowDailyHours_(dailyRows);
  return data;
};

const readActivityPayload_ = () => {
  const cached = readCachedPayload_(ACTIVITY_PAYLOAD_CACHE_KEY);
  if (cached) {
    return cached;
  }
  const data = buildActivityPayload_();
  writeCachedPayload_(data, ACTIVITY_PAYLOAD_CACHE_KEY);
  return data;
};

function refreshPayloadCache() {
  try {
    writeCachedPayload_(buildPayload_(), PAYLOAD_CACHE_KEY);
    writeCachedPayload_(buildActivityPayload_(), ACTIVITY_PAYLOAD_CACHE_KEY);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function setupPayloadCacheTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'refreshPayloadCache')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('refreshPayloadCache').timeBased().everyMinutes(5).create();
}

// A JSONP callback must be a plain JavaScript identifier path; anything
// else would be reflected verbatim into a JavaScript response (the same
// validation bucket-list-gas applies).
const isValidCallback_ = callback =>
  typeof callback === 'string' &&
  /^[A-Za-z_$][0-9A-Za-z_$]*(\.[A-Za-z_$][0-9A-Za-z_$]*)*$/.test(callback);

// Helper to create the final output for doGet
const createJsonpOutput = (data, callback) => {
  const output = ContentService.createTextOutput();
  if (callback && isValidCallback_(callback)) {
    output.setMimeType(ContentService.MimeType.JAVASCRIPT);
    output.setContent(`${callback}&&${callback}(${JSON.stringify(data)});`);
  } else {
    output.setMimeType(ContentService.MimeType.JSON);
    output.setContent(JSON.stringify(data));
  }
  return output;
};

const createJsonOutput = data => createJsonpOutput(data, null);

// --- period_summaries: computed from daily_nutrition -------------------
// Weekly (Monday-Sunday) aggregates over the completed daily_nutrition
// rows. A week with all 7 days completed is reported with its Monday and
// Sunday; a partial week is reported over its completed days only.
const formatDateStr_ = dt => {
  const pad = n => String(n).padStart(2, '0');
  return `${dt.getUTCFullYear()}-${pad(dt.getUTCMonth() + 1)}-${pad(dt.getUTCDate())}`;
};

// A YYYY-MM-DD key that names a day which actually exists (the Date
// constructor silently rolls 2026-02-30 over to March 2).
const isRealDateKey_ = key => {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) {
    return false;
  }
  const [y, m, d] = key.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
};

const mondayOfWeek_ = dateStr => {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() - ((dt.getUTCDay() + 6) % 7));
  return formatDateStr_(dt);
};

const addDays_ = (dateStr, days) => {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  dt.setUTCDate(dt.getUTCDate() + days);
  return formatDateStr_(dt);
};

const computePeriodSummaries_ = dailyRows => {
  // Some rows were stored as Date cells and arrive as ISO datetimes
  // ("2026-10-31T00:00:00+09:00"); only the date prefix matters here.
  const completed = (dailyRows || [])
    .filter(row => row && isRealDateKey_(String(row.date || '').slice(0, 10))
      && row.completeness === '完了'
      && weeklyRssNum_(row.intake_kcal) !== null
      && weeklyRssNum_(row.expenditure_kcal) !== null
      && weeklyRssNum_(row.balance_kcal) !== null)
    .map(row => ({ ...row, date: String(row.date).slice(0, 10) }));
  // One row per date: a duplicated date keeps its last row (the same
  // rule weeklyRssByDate_ applies), so a date is never counted twice.
  const byDate = new Map();
  completed.forEach(row => byDate.set(row.date, row));
  const deduped = [...byDate.values()].sort((a, b) => (a.date < b.date ? -1 : 1));
  const byWeek = new Map();
  deduped.forEach(row => {
    const monday = mondayOfWeek_(row.date);
    if (!byWeek.has(monday)) {
      byWeek.set(monday, []);
    }
    byWeek.get(monday).push(row);
  });
  return [...byWeek.keys()].sort().map(monday => {
    const rows = byWeek.get(monday);
    const days = rows.length;
    const totalIntake = rows.reduce((sum, row) => sum + weeklyRssNum_(row.intake_kcal), 0);
    const totalExpenditure = rows.reduce((sum, row) => sum + weeklyRssNum_(row.expenditure_kcal), 0);
    const totalBalance = rows.reduce((sum, row) => sum + weeklyRssNum_(row.balance_kcal), 0);
    const full = days === 7;
    return {
      start_date: full ? monday : rows[0].date,
      end_date: full ? addDays_(monday, 6) : rows[days - 1].date,
      days,
      average_intake_kcal: Math.round(totalIntake / days),
      average_expenditure_kcal: Math.round(totalExpenditure / days),
      total_balance_kcal: totalBalance,
      average_balance_kcal: Math.round(totalBalance / days),
      completeness: full ? '完了' : '途中集計',
      source: 'daily_nutrition 集計',
      notes: full ? '月〜日の週集計' : '完了日のみで集計',
    };
  });
};

function doGetInner_(e) {
  const params = (e && e.parameter) || {};

  if (params.action === 'weekly_rss') {
    return serveWeeklyRss_(params);
  }

  if (params.action === 'apple_health') {
    return serveAppleHealthGet_(params);
  }

  if (params.action === 'statusboard_summary') {
    return serveStatusboardSummary_(params);
  }

  let shareSession = null;
  try {
    if (params.action === 'urlfetch_stats') {
      if (!urlFetchStatsTokenMatches_(params.token)) requireOwnerAuth_(e);
      return createJsonOutput({ ok: true, counts: urlFetchStats_() });
    }
    if (params.action === 'exchange_session') {
      verifyGoogleIdTokenOrThrow_(extractIdToken_(e));
      return createJsonOutput(issueOwnerSession_());
    }
    if (params.action === 'revoke_session') {
      return createJsonOutput(revokeOwnerSession_(params.session_token || ''));
    }
    if (params.action === 'issue_share' || params.action === 'revoke_share') {
      requireOwnerAuth_(e);
      return createJsonOutput(
        params.action === 'issue_share' ? issueShareSession_() : revokeShareSession_()
      );
    }
    if (params.session_token) {
      if (!validateOwnerToken_(params.session_token)) {
        throw new Error('session expired or invalid');
      }
    } else if (params.share_token) {
      shareSession = validateShareToken_(params.share_token);
      if (!shareSession) {
        throw new Error('share session expired or invalid');
      }
    } else {
      verifyGoogleIdTokenOrThrow_(extractIdToken_(e));
    }
  } catch (error) {
    const message = (error && error.message) || 'unauthorized';
    const status = message === 'forbidden email' ? 403 : 401;
    return createJsonOutput({ status, error: message });
  }

  if (params.sheet) {
    if (params.sheet === 'period_summaries') {
      const daily = readSheetObjects_('daily_nutrition');
      return createJsonpOutput(computePeriodSummaries_(daily || []), params.callback);
    }
    if (!SHEET_NAMES.includes(params.sheet)) {
      return createJsonOutput({ error: 'sheet_not_found', sheet: params.sheet });
    }
    const objects = readSheetObjects_(params.sheet);
    if (!objects) {
      return createJsonOutput({ error: 'sheet_not_found', sheet: params.sheet });
    }
    return createJsonpOutput(objects, params.callback);
  }

  const data = params.scope === 'activity' ? readActivityPayload_() : readPayload_();
  if (shareSession) {
    data._share = { expires_at: shareSession.expires_at };
  }
  return createJsonpOutput(data, params.callback);
}

export function doGet(e) {
  try {
    return doGetInner_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

// --- Weekly review RSS (action=weekly_rss) ------------------------------
// GET /exec?action=weekly_rss&token=<redacted> returns a weekly
// review of the health data as an RSS 2.0 feed for /reader,
// mirroring the /social and /asset dashboard feeds: one item per
// week, delivered Mondays at 06:20 (Asia/Tokyo), covering the
// previous Monday-Sunday week in full. The item is computed on
// the fly from the same sheet data the JSON API serves. The guid
// is the slot's Monday date, so re-fetching never duplicates an
// item. The items carry real weight figures, so the feed is
// token-gated by the WEEKLY_RSS_TOKEN script property and fails
// closed: while the property is unset, or the token mismatches,
// every request is refused.

const WEEKLY_RSS_TOKEN_PROPERTY = 'WEEKLY_RSS_TOKEN';
const WEEKLY_RSS_TIME = '06:20:00';
const WEEKLY_RSS_CHANNEL = {
  title: '健康ウィークリー',
  link: 'https://freddiefujiwara.com/health/',
  description: '健康データの週次レビュー（毎週月曜6:20）',
};
const WEEKLY_RSS_SHEETS = [
  'body_composition',
  'daily_nutrition',
  'steps',
  'chat_activity',
  'sleep_estimates',
  'lab_results',
  'goals_settings',
];
const WEEKLY_RSS_JST_OFFSET_MS = 9 * 60 * 60 * 1000;
const WEEKLY_RSS_SUMMARY_CHARS = 140;
const WEEKLY_RSS_WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];
const WEEKLY_RSS_DEFAULT_KCAL_PER_KG = 7700;

// The JST calendar date (YYYY-MM-DD) containing the instant. Date-key
// arithmetic below reuses addDays_ / mondayOfWeek_ from the
// period_summaries section: for plain YYYY-MM-DD keys they agree with
// the JST-based computation.
const weeklyRssJstDateKey_ = ms => formatDateStr_(new Date(ms + WEEKLY_RSS_JST_OFFSET_MS));

const weeklyRssWeekday_ = dateKey =>
  WEEKLY_RSS_WEEKDAYS[new Date(Date.parse(dateKey + 'T00:00:00Z')).getUTCDay()];

const weeklyRssMd_ = dateKey => {
  const parts = dateKey.split('-');
  return Number(parts[1]) + '/' + Number(parts[2]);
};

const weeklyRssDayLabel_ = dateKey =>
  weeklyRssMd_(dateKey) + '（' + weeklyRssWeekday_(dateKey) + '）';

// The current delivery slot: the most recent Monday 06:20 JST.
// The covered week is the Monday-Sunday week that ended the day
// before the slot Monday. Returns { mondayKey, atMs, weekStartKey,
// weekEndKey }.
export const weeklyRssSlot_ = nowMs => {
  const todayKey = weeklyRssJstDateKey_(nowMs);
  const thisMondayKey = mondayOfWeek_(todayKey);
  const thisMondayAtMs = Date.parse(thisMondayKey + 'T' + WEEKLY_RSS_TIME + '+09:00');
  const mondayKey =
    thisMondayAtMs <= nowMs ? thisMondayKey : addDays_(thisMondayKey, -7);
  return {
    mondayKey,
    atMs: Date.parse(mondayKey + 'T' + WEEKLY_RSS_TIME + '+09:00'),
    weekStartKey: addDays_(mondayKey, -7),
    weekEndKey: addDays_(mondayKey, -1),
  };
};

const escapeWeeklyXmlText_ = value => {
  let text;
  try {
    text = String(value === null || value === undefined ? '' : value);
  } catch (error) {
    text = '';
  }
  return text
    // XML 1.0 cannot carry lone surrogates or C0 controls other than
    // tab / LF / CR: lone surrogates become U+FFFD, controls are cut.
    .replace(/([\uD800-\uDBFF][\uDC00-\uDFFF])|[\uD800-\uDFFF]/g, (match, pair) => pair || '\uFFFD')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
};

const createWeeklyXmlResponse_ = xml => {
  const output = ContentService.createTextOutput();
  output.setMimeType(ContentService.MimeType.XML);
  output.setContent(xml);
  return output;
};

// Builds the RSS 2.0 document from weekly review items.
export const buildWeeklyRss_ = items => {
  const lines = [
    '<?xml version="1.0" encoding="UTF-8"?>',
    '<rss version="2.0">',
    '<channel>',
    '<title>' + escapeWeeklyXmlText_(WEEKLY_RSS_CHANNEL.title) + '</title>',
    '<link>' + escapeWeeklyXmlText_(WEEKLY_RSS_CHANNEL.link) + '</link>',
    '<description>' + escapeWeeklyXmlText_(WEEKLY_RSS_CHANNEL.description) + '</description>',
  ];
  (items || []).forEach(item => {
    if (!item || !item.guid || !item.pubDate) {
      return;
    }
    lines.push(
      '<item>',
      '<title>' + escapeWeeklyXmlText_(item.title || '') + '</title>',
      '<link>' + escapeWeeklyXmlText_(WEEKLY_RSS_CHANNEL.link) + '</link>',
      '<guid isPermaLink="false">' + escapeWeeklyXmlText_(item.guid) + '</guid>',
      '<pubDate>' + item.pubDate + '</pubDate>',
      '<description>' + escapeWeeklyXmlText_(item.descriptionText || '') + '</description>',
      '</item>',
    );
  });
  lines.push('</channel>', '</rss>');
  return lines.join('\n');
};

// Numbers and numeric strings only: a bare Number() would invent
// measurements out of booleans (true -> 1), single-element arrays
// ([90.5] -> 90.5), blank strings ('' -> 0) and Date cells (epoch ms).
const weeklyRssNum_ = value => {
  if (typeof value === 'number') {
    return Number.isFinite(value) ? value : null;
  }
  if (typeof value === 'string' && value.trim() !== '') {
    const parsed = Number(value);
    return Number.isFinite(parsed) ? parsed : null;
  }
  return null;
};

// Count-like fields (steps, minutes, tallies): a negative count is a
// deformed measurement, not a value.
const weeklyRssCount_ = value => {
  const parsed = weeklyRssNum_(value);
  return parsed !== null && parsed >= 0 ? parsed : null;
};

// Total text coercion for fields printed into the feed: strings pass,
// numbers and booleans stringify, anything else (including objects
// whose toString is not callable) reads as empty instead of throwing
// or printing "[object Object]".
const weeklyRssText_ = value => {
  if (typeof value === 'string') {
    return value;
  }
  if (typeof value === 'number' || typeof value === 'boolean') {
    return String(value);
  }
  return '';
};

const weeklyRssDate10_ = value => weeklyRssText_(value).slice(0, 10);

const weeklyRssFmtInt_ = value => String(Math.round(value)).replace(/\B(?=(\d{3})+(?!\d))/g, ',');

// Round to one decimal. The scale-up must not manufacture Infinity
// out of a finite value: above ~1.8e307, value * 10 overflows and
// toFixed would print "Infinity". Such values keep their own digits
// (toFixed renders them in exponential form, still finite).
const weeklyRssFmt1_ = value => {
  const rounded = Math.round(value * 10) / 10;
  return (Number.isFinite(rounded) ? rounded : value).toFixed(1);
};

const weeklyRssFmtSignedInt_ = value =>
  (value > 0 ? '+' : value < 0 ? '-' : '±') + weeklyRssFmtInt_(Math.abs(value));

const weeklyRssFmtSigned1_ = value =>
  (value > 0 ? '+' : value < 0 ? '-' : '±') + weeklyRssFmt1_(Math.abs(value));

const weeklyRssFmtDuration_ = minutes => {
  const total = Math.round(minutes);
  const hours = Math.floor(total / 60);
  const rest = total % 60;
  return hours + '時間' + String(rest).padStart(2, '0') + '分';
};

const weeklyRssByDate_ = rows => {
  const map = {};
  (Array.isArray(rows) ? rows : []).forEach(row => {
    if (row && row.date) {
      map[weeklyRssDate10_(row.date)] = row;
    }
  });
  return map;
};

const weeklyRssWeekDates_ = slot => {
  const dates = [];
  for (let i = 0; i < 7; i += 1) {
    dates.push(addDays_(slot.weekStartKey, i));
  }
  return dates;
};

// Empirical kcal-per-kg factor, the same computation the front
// end runs: anchors are the first and latest body-composition
// measurements on/after the first completed nutrition date, and
// the factor is the cumulative balance between them divided by
// the weight lost. Null when it cannot be computed.
const weeklyRssEmpirical_ = (bodyRows, nutritionRows) => {
  const completed = (Array.isArray(nutritionRows) ? nutritionRows : [])
    .filter(row => row && row.completeness === '完了' && weeklyRssNum_(row.balance_kcal) !== null)
    .map(row => ({ date: weeklyRssDate10_(row.date), balanceKcal: weeklyRssNum_(row.balance_kcal) }))
    .filter(row => isRealDateKey_(row.date))
    .sort((a, b) => (a.date < b.date ? -1 : 1));
  if (!completed.length) {
    return null;
  }
  const firstCompletedDate = completed[0].date;
  const anchors = (Array.isArray(bodyRows) ? bodyRows : [])
    .filter(row => row && weeklyRssNum_(row.weight_kg) !== null)
    .map(row => ({ date: weeklyRssDate10_(row.date), weightKg: weeklyRssNum_(row.weight_kg) }))
    .filter(row => isRealDateKey_(row.date) && row.date >= firstCompletedDate)
    .sort((a, b) => (a.date < b.date ? -1 : 1));
  if (anchors.length < 2) {
    return null;
  }
  const first = anchors[0];
  const last = anchors[anchors.length - 1];
  let totalBalance = 0;
  completed.forEach(row => {
    if (row.date > first.date && row.date <= last.date) {
      totalBalance += row.balanceKcal;
    }
  });
  const lossKg = first.weightKg - last.weightKg;
  if (totalBalance >= 0 || lossKg <= 0) {
    return null;
  }
  const kcalPerKg = Math.round(-totalBalance / lossKg);
  if (!Number.isFinite(kcalPerKg) || kcalPerKg < 1) {
    // A factor that rounds to 0 kcal/kg is unusable: the forecasts
    // divide by it and would print Infinity.
    return null;
  }
  return {
    kcalPerKg,
    fromDate: first.date,
    toDate: last.date,
    totalBalanceKcal: totalBalance,
  };
};

// Builds the weekly review item for the current slot. `data`
// holds the sheet rows keyed by sheet name, in the same shape
// the JSON API serves.
export const buildWeeklyReviewItem_ = (data, nowMs) => {
  const slot = weeklyRssSlot_(nowMs);
  const weekDates = weeklyRssWeekDates_(slot);
  // Sheet values arrive as arrays from readSheetObjects_; anything
  // else reads as an empty sheet rather than throwing here.
  const sheetRows = name => (data && Array.isArray(data[name]) ? data[name] : []);
  const bodyRows = sheetRows('body_composition')
    .filter(row => row && weeklyRssNum_(row.weight_kg) !== null)
    .map(row => ({ ...row, date: weeklyRssDate10_(row.date) }))
    .filter(row => isRealDateKey_(row.date))
    .sort((a, b) => (a.date < b.date ? -1 : 1));
  const nutritionByDate = weeklyRssByDate_(sheetRows('daily_nutrition'));
  const stepsByDate = weeklyRssByDate_(sheetRows('steps'));
  const activityByDate = weeklyRssByDate_(sheetRows('chat_activity'));
  const sleepByDate = weeklyRssByDate_(sheetRows('sleep_estimates'));
  const goalByItem = {};
  sheetRows('goals_settings').forEach(row => {
    const item = weeklyRssText_(row && row.item);
    if (item) {
      goalByItem[item] = row;
    }
  });
  const goalValue = item => {
    const row = goalByItem[item];
    return row ? weeklyRssNum_(row.value) : null;
  };

  const lines = [];
  let predictedNowInfo = null;
  const section = title => {
    lines.push('');
    lines.push('■ ' + title);
  };

  // --- Body composition -------------------------------------------
  section('体重・体組成');
  const weekBody = bodyRows.filter(row => row.date >= slot.weekStartKey && row.date <= slot.weekEndKey);
  if (weekBody.length) {
    weekBody.forEach(row => {
      const weightKg = weeklyRssNum_(row.weight_kg);
      if (weightKg === null) {
        return;
      }
      const parts = ['体重 ' + weeklyRssFmt1_(weightKg) + ' kg'];
      if (weeklyRssNum_(row.body_fat_percent) !== null) {
        parts.push('体脂肪率 ' + weeklyRssFmt1_(row.body_fat_percent) + '%');
      }
      if (weeklyRssNum_(row.fat_mass_kg) !== null) {
        parts.push('脂肪量 ' + weeklyRssFmt1_(row.fat_mass_kg) + ' kg');
      }
      if (weeklyRssNum_(row.muscle_mass_kg) !== null) {
        parts.push('筋肉量 ' + weeklyRssFmt1_(row.muscle_mass_kg) + ' kg');
      }
      if (weeklyRssNum_(row.visceral_fat_level) !== null) {
        parts.push('内臓脂肪レベル ' + weeklyRssNum_(row.visceral_fat_level));
      }
      if (weeklyRssNum_(row.bmi) !== null) {
        parts.push('BMI ' + weeklyRssFmt1_(row.bmi));
      }
      lines.push(weeklyRssDayLabel_(row.date) + ' ' + parts.join('・'));
    });
  } else {
    lines.push('この週の実測はありません。');
  }
  const bodyUpToWeek = bodyRows.filter(row => row.date <= slot.weekEndKey);
  const latest = bodyUpToWeek.length ? bodyUpToWeek[bodyUpToWeek.length - 1] : null;
  const previous = bodyUpToWeek.length >= 2 ? bodyUpToWeek[bodyUpToWeek.length - 2] : null;
  if (latest) {
    let latestLine =
      '最新の実測：' + weeklyRssMd_(latest.date) + ' ' + weeklyRssFmt1_(latest.weight_kg) + ' kg';
    if (previous) {
      latestLine +=
        '（前回 ' + weeklyRssMd_(previous.date) + ' 比 ' +
        weeklyRssFmtSigned1_(latest.weight_kg - previous.weight_kg) + ' kg）';
    }
    lines.push(latestLine);
    // The starting reference comes from goals_settings (開始時体重,
    // whose unit_or_date carries the start date); the earliest
    // full-date measurement is the fallback. Partial dates such
    // as "2018-09" (month precision) never reach this point
    // because bodyRows only keeps full dates.
    const startGoalRow = goalByItem['開始時体重'];
    let startRef = null;
    if (startGoalRow && weeklyRssNum_(startGoalRow.value) !== null) {
      const dateMatch = weeklyRssText_(startGoalRow.unit_or_date).match(/\d{4}-\d{2}-\d{2}/);
      startRef = {
        date: dateMatch ? dateMatch[0] : null,
        weightKg: weeklyRssNum_(startGoalRow.value),
      };
    } else if (bodyRows.length) {
      startRef = { date: bodyRows[0].date, weightKg: weeklyRssNum_(bodyRows[0].weight_kg) };
    }
    if (startRef && startRef.weightKg > 0 && startRef.date !== latest.date) {
      const totalChange = latest.weight_kg - startRef.weightKg;
      const pct = (totalChange / startRef.weightKg) * 100;
      // A start weight near zero makes the percentage overflow; the
      // line is only meaningful with a finite percentage.
      if (Number.isFinite(pct)) {
        lines.push(
          '開始時（' + (startRef.date ? weeklyRssMd_(startRef.date) + ' ' : '') +
            weeklyRssFmt1_(startRef.weightKg) +
            ' kg）から累計 ' + weeklyRssFmtSigned1_(totalChange) + ' kg（' +
            weeklyRssFmtSigned1_(pct) + '%）',
        );
      }
    }
    const interimGoal = goalValue('中間目標');
    const finalGoal = goalValue('最終目標');
    const goalParts = [];
    if (interimGoal !== null) {
      goalParts.push(
        '中間目標 ' + weeklyRssFmt1_(interimGoal) + ' kg まで あと ' +
          weeklyRssFmt1_(Math.max(latest.weight_kg - interimGoal, 0)) + ' kg',
      );
    }
    if (finalGoal !== null) {
      goalParts.push(
        '最終目標 ' + weeklyRssFmt1_(finalGoal) + ' kg まで あと ' +
          weeklyRssFmt1_(Math.max(latest.weight_kg - finalGoal, 0)) + ' kg',
      );
    }
    if (goalParts.length) {
      lines.push(goalParts.join('／'));
    }
  }

  // Empirical factor, recent pace and forecasts (same figures
  // the overview cards show).
  const empirical = weeklyRssEmpirical_(sheetRows('body_composition'), sheetRows('daily_nutrition'));
  const kcalPerKg = empirical ? empirical.kcalPerKg : WEEKLY_RSS_DEFAULT_KCAL_PER_KG;
  if (empirical) {
    lines.push(
      '実測換算：体重 1 kg あたり ' + weeklyRssFmtInt_(empirical.kcalPerKg) + ' kcal（' +
        weeklyRssMd_(empirical.fromDate) + '〜' + weeklyRssMd_(empirical.toDate) +
        ' の累積収支 ' + weeklyRssFmtSignedInt_(empirical.totalBalanceKcal) + ' kcal から算出）',
    );
  } else {
    lines.push('実測換算はデータ不足のため、理論値 7,700 kcal/kg で計算しています。');
  }
  const completedUpToWeek = sheetRows('daily_nutrition')
    .filter(row => row && row.completeness === '完了'
      && isRealDateKey_(weeklyRssDate10_(row.date))
      && weeklyRssDate10_(row.date) <= slot.weekEndKey
      // A completed row whose balance does not parse is excluded
      // rather than counted as 0 (weeklyRssEmpirical_'s rule).
      && weeklyRssNum_(row.balance_kcal) !== null)
    .sort((a, b) => (weeklyRssDate10_(a.date) < weeklyRssDate10_(b.date) ? -1 : 1));
  const last30 = completedUpToWeek.slice(-30);
  const avgBalance30 = last30.length
    ? last30.reduce((acc, row) => acc + (weeklyRssNum_(row.balance_kcal) || 0), 0) / last30.length
    : null;
  if (avgBalance30 !== null) {
    lines.push('直近30日（完了日）の平均収支：' + weeklyRssFmtSignedInt_(Math.round(avgBalance30)) + ' kcal/日');
  }
  // Predicted weight at output time: the latest measurement plus
  // the completed balances recorded after it, converted with the
  // same factor (the end point of the front-end's actual-balance
  // projection).
  const latestWeightKg = latest ? weeklyRssNum_(latest.weight_kg) : null;
  if (latest && latestWeightKg !== null) {
    let sumAfterAnchor = 0;
    let lastAfterAnchorDate = null;
    completedUpToWeek.forEach(row => {
      const key = weeklyRssDate10_(row.date);
      if (key > latest.date) {
        sumAfterAnchor += weeklyRssNum_(row.balance_kcal) || 0;
        lastAfterAnchorDate = key;
      }
    });
    if (lastAfterAnchorDate) {
      predictedNowInfo = {
        weightKg: latestWeightKg + sumAfterAnchor / kcalPerKg,
        asOf: lastAfterAnchorDate,
        sumKcal: sumAfterAnchor,
      };
      lines.push(
        '出力時点の推定体重：' + weeklyRssFmt1_(predictedNowInfo.weightKg) + ' kg（' +
          weeklyRssMd_(lastAfterAnchorDate) + ' 時点。最新実測 ' + weeklyRssMd_(latest.date) +
          ' の ' + weeklyRssFmt1_(latestWeightKg) + ' kg から、完了した収支の累計 ' +
          weeklyRssFmtSignedInt_(sumAfterAnchor) + ' kcal を実測換算で換算）',
      );
    }
  }
  if (latest && latestWeightKg !== null && avgBalance30 !== null) {
    const predicted30 = latestWeightKg + (avgBalance30 * 30) / kcalPerKg;
    lines.push('このペースでの30日後予測：' + weeklyRssFmt1_(predicted30) + ' kg');
    if (avgBalance30 < 0) {
      const reachLine = (label, goalKg) => {
        if (goalKg === null) {
          return null;
        }
        const remaining = latestWeightKg - goalKg;
        if (remaining <= 0) {
          return label + ' ' + weeklyRssFmt1_(goalKg) + ' kg には到達済みです';
        }
        const days = Math.ceil((remaining * kcalPerKg) / -avgBalance30);
        const reachDate = addDays_(latest.date, days);
        if (!isRealDateKey_(reachDate)) {
          // A near-zero daily pace pushes the forecast beyond the
          // representable date range; omit it rather than print NaN.
          return null;
        }
        return (
          label + ' ' + weeklyRssFmt1_(goalKg) + ' kg の到達予測：' +
          reachDate.replace(/-/g, '/')
        );
      };
      const interimLine = reachLine('中間目標', goalValue('中間目標'));
      const finalLine = reachLine('最終目標', goalValue('最終目標'));
      if (interimLine) {
        lines.push(interimLine);
      }
      if (finalLine) {
        lines.push(finalLine);
      }
    }
  }

  // --- Nutrition ---------------------------------------------------
  section('栄養（からサポ）');
  let weekIntake = 0;
  let weekExpenditure = 0;
  let weekBalance = 0;
  let completedDays = 0;
  weekDates.forEach(dateKey => {
    const row = nutritionByDate[dateKey];
    if (!row || weeklyRssNum_(row.intake_kcal) === null) {
      lines.push(weeklyRssDayLabel_(dateKey) + ' 記録なし');
      return;
    }
    const intake = weeklyRssNum_(row.intake_kcal);
    const expenditure = weeklyRssNum_(row.expenditure_kcal);
    const balance = weeklyRssNum_(row.balance_kcal);
    let line =
      weeklyRssDayLabel_(dateKey) +
      ' 摂取 ' + weeklyRssFmtInt_(intake) +
      '／消費 ' + (expenditure === null ? '—' : weeklyRssFmtInt_(expenditure)) +
      '／収支 ' + (balance === null ? '—' : weeklyRssFmtSignedInt_(balance)) + ' kcal';
    const completeness = weeklyRssText_(row.completeness);
    if (completeness && completeness !== '完了') {
      line += '（' + completeness + '）';
    }
    lines.push(line);
    if (weeklyRssNum_(row.protein_g) !== null) {
      const nutrientParts = ['タンパク質 ' + weeklyRssFmtInt_(row.protein_g) + ' g'];
      if (weeklyRssNum_(row.fat_g) !== null) {
        nutrientParts.push('脂質 ' + weeklyRssFmtInt_(row.fat_g) + ' g');
      }
      if (weeklyRssNum_(row.carbohydrates_g) !== null) {
        nutrientParts.push('炭水化物 ' + weeklyRssFmtInt_(row.carbohydrates_g) + ' g');
      }
      if (weeklyRssNum_(row.salt_g) !== null) {
        nutrientParts.push('塩分 ' + weeklyRssFmt1_(row.salt_g) + ' g');
      }
      lines.push('　栄養素：' + nutrientParts.join('・'));
    }
    if (row.completeness === '完了') {
      completedDays += 1;
      weekIntake += intake;
      weekExpenditure += expenditure || 0;
      weekBalance += balance || 0;
    }
  });
  if (completedDays) {
    lines.push(
      '週の合計（完了 ' + completedDays + ' 日）：摂取 ' + weeklyRssFmtInt_(weekIntake) +
        '／消費 ' + weeklyRssFmtInt_(weekExpenditure) +
        '／収支 ' + weeklyRssFmtSignedInt_(weekBalance) + ' kcal',
    );
    lines.push(
      '1日平均：摂取 ' + weeklyRssFmtInt_(weekIntake / completedDays) +
        '／消費 ' + weeklyRssFmtInt_(weekExpenditure / completedDays) +
        '／収支 ' + weeklyRssFmtSignedInt_(Math.round(weekBalance / completedDays)) + ' kcal',
    );
  }
  const energyGoal = goalValue('エネルギー目標');
  const proteinGoal = goalValue('タンパク質目標');
  const saltGoal = goalValue('塩分目標');
  if (energyGoal !== null || proteinGoal !== null || saltGoal !== null) {
    const targetParts = [];
    if (energyGoal !== null) {
      targetParts.push('エネルギー ' + weeklyRssFmtInt_(energyGoal) + ' kcal/日');
    }
    if (proteinGoal !== null) {
      targetParts.push('タンパク質 ' + weeklyRssFmtInt_(proteinGoal) + ' g/日');
    }
    if (saltGoal !== null) {
      targetParts.push('塩分 ' + weeklyRssFmt1_(saltGoal) + ' g/日');
    }
    lines.push('栄養指導の目標：' + targetParts.join('・'));
  }

  // --- Steps --------------------------------------------------------
  section('歩数');
  let totalSteps = 0;
  let stepsDays = 0;
  weekDates.forEach(dateKey => {
    const row = stepsByDate[dateKey];
    if (!row || weeklyRssCount_(row.steps) === null) {
      lines.push(weeklyRssDayLabel_(dateKey) + ' 記録なし');
      return;
    }
    const stepCount = weeklyRssCount_(row.steps);
    let line = weeklyRssDayLabel_(dateKey) + ' ' + weeklyRssFmtInt_(stepCount) + ' 歩';
    const extras = [];
    if (weeklyRssCount_(row.distance_walking_running_m) !== null) {
      extras.push(weeklyRssFmtInt_(weeklyRssCount_(row.distance_walking_running_m)) + ' m');
    }
    if (weeklyRssCount_(row.flights_climbed) !== null) {
      extras.push(weeklyRssFmtInt_(weeklyRssCount_(row.flights_climbed)) + ' 階');
    }
    if (extras.length) {
      line += '（' + extras.join('・') + '）';
    }
    const completeness = weeklyRssText_(row.completeness);
    if (completeness && completeness !== '完了') {
      line += '（' + completeness + '）';
    }
    lines.push(line);
    totalSteps += stepCount;
    stepsDays += 1;
  });
  if (stepsDays) {
    lines.push(
      '週の合計：' + weeklyRssFmtInt_(totalSteps) + ' 歩（1日平均 ' +
        weeklyRssFmtInt_(totalSteps / stepsDays) + ' 歩）',
    );
  }

  // --- Activity ------------------------------------------------------
  section('活動時間');
  let totalEngaged = 0;
  let activityDays = 0;
  weekDates.forEach(dateKey => {
    const row = activityByDate[dateKey];
    if (!row || weeklyRssCount_(row.engaged_minutes_est) === null) {
      lines.push(weeklyRssDayLabel_(dateKey) + ' 記録なし');
      return;
    }
    const engaged = weeklyRssCount_(row.engaged_minutes_est);
    let line = weeklyRssDayLabel_(dateKey) + ' ' + weeklyRssFmtDuration_(engaged);
    const bits = [];
    if (weeklyRssCount_(row.user_message_count) !== null) {
      bits.push('活動 ' + weeklyRssFmtInt_(weeklyRssCount_(row.user_message_count)) + ' 回');
    }
    if (weeklyRssCount_(row.late_night_message_count) !== null) {
      bits.push('深夜帯 ' + weeklyRssFmtInt_(weeklyRssCount_(row.late_night_message_count)) + ' 回');
    }
    if (bits.length) {
      line += '（' + bits.join('・') + '）';
    }
    lines.push(line);
    totalEngaged += engaged;
    activityDays += 1;
  });
  if (activityDays) {
    lines.push(
      '週の合計：' + weeklyRssFmtDuration_(totalEngaged) + '（1日平均 ' +
        weeklyRssFmtDuration_(totalEngaged / activityDays) + '）',
    );
  }

  // --- Sleep estimates ------------------------------------------------
  section('睡眠（推定）');
  let totalSleep = 0;
  let sleepDays = 0;
  weekDates.forEach(dateKey => {
    const row = sleepByDate[dateKey];
    if (!row || weeklyRssCount_(row.duration_minutes_est) === null) {
      lines.push(weeklyRssDayLabel_(dateKey) + ' 記録なし');
      return;
    }
    const duration = weeklyRssCount_(row.duration_minutes_est);
    lines.push(
      weeklyRssDayLabel_(dateKey) + ' ' + (weeklyRssText_(row.sleep_start_est) || '—') + '〜' +
        (weeklyRssText_(row.sleep_end_est) || '—') + '（' + weeklyRssFmtDuration_(duration) + '）',
    );
    totalSleep += duration;
    sleepDays += 1;
  });
  if (sleepDays) {
    lines.push('1日平均：' + weeklyRssFmtDuration_(totalSleep / sleepDays));
  }
  lines.push('※睡眠は活動記録からの推定です。');

  // --- Lab results ------------------------------------------------------
  section('検査結果');
  const weekLabs = sheetRows('lab_results').filter(row => {
    const date = weeklyRssDate10_(row && row.date);
    return isRealDateKey_(date) && date >= slot.weekStartKey && date <= slot.weekEndKey;
  });
  if (weekLabs.length) {
    const labDates = [...new Set(weekLabs.map(row => weeklyRssDate10_(row.date)))].sort();
    labDates.forEach(dateKey => {
      lines.push(weeklyRssDayLabel_(dateKey) + ' の検査');
      weekLabs
        .filter(row => weeklyRssDate10_(row.date) === dateKey)
        .forEach(row => {
          let line = '・' + weeklyRssText_(row.item) + ' ' + weeklyRssText_(row.value);
          const unit = weeklyRssText_(row.unit);
          if (unit) {
            line += ' ' + unit;
          }
          const flag = weeklyRssText_(row.flag);
          if (flag) {
            line += '（' + flag + '）';
          }
          lines.push(line);
        });
    });
  } else {
    lines.push('この週の新しい検査結果はありません。');
  }

  // --- Summary ----------------------------------------------------------
  let summary =
    weeklyRssMd_(slot.weekStartKey) + '〜' + weeklyRssMd_(slot.weekEndKey) + 'の週次レビュー。';
  if (latest) {
    summary +=
      '体重の最新実測は ' + weeklyRssFmt1_(latest.weight_kg) + ' kg（' +
      weeklyRssMd_(latest.date) + '）。';
  }
  if (predictedNowInfo) {
    summary += '推定体重は ' + weeklyRssFmt1_(predictedNowInfo.weightKg) + ' kg。';
  }
  if (completedDays) {
    summary +=
      '週の収支は合計 ' + weeklyRssFmtSignedInt_(weekBalance) + ' kcal（1日平均 ' +
      weeklyRssFmtSignedInt_(Math.round(weekBalance / completedDays)) + ' kcal）。';
  }
  if (stepsDays) {
    summary += '歩数は合計 ' + weeklyRssFmtInt_(totalSteps) + ' 歩。';
  }
  if (sleepDays) {
    summary += '推定睡眠は1日平均 ' + weeklyRssFmtDuration_(totalSleep / sleepDays) + '。';
  }
  summary = summary.slice(0, WEEKLY_RSS_SUMMARY_CHARS);

  return {
    title:
      weeklyRssMd_(slot.weekStartKey) + '〜' + weeklyRssMd_(slot.weekEndKey) + ' 健康ウィークリー',
    guid: 'health-weekly-' + slot.mondayKey,
    pubDate: new Date(slot.atMs).toUTCString(),
    descriptionText:
      summary + '\n-------\n' + lines.join('\n') + '\n詳しくは ' + WEEKLY_RSS_CHANNEL.link,
  };
};

// Serves action=weekly_rss. The token check comes first and
// fails closed: an unset WEEKLY_RSS_TOKEN refuses every request.
const serveWeeklyRss_ = params => {
  const expected = getScriptProperty_(WEEKLY_RSS_TOKEN_PROPERTY);
  if (!expected || !params.token || params.token !== expected) {
    return createJsonOutput({ ok: false, status: 403, error: 'invalid token' });
  }
  try {
    const data = {};
    WEEKLY_RSS_SHEETS.forEach(name => {
      data[name] = readSheetObjects_(name) || [];
    });
    const item = buildWeeklyReviewItem_(data, Date.now());
    return createWeeklyXmlResponse_(buildWeeklyRss_(item ? [item] : []));
  } catch (err) {
    return createJsonOutput({
      ok: false,
      status: 502,
      error: 'feed unavailable: ' + (err && err.message ? err.message : String(err)),
    });
  }
};

// --- Withings measurements ingest (doPost) ---------------------------
// The home server scrapes Withings Body Comp measurements once a day
// and POSTs them here; health-gas records them in the shared
// body_composition sheet alongside the clinic TANITA rows (the GAS
// data-ownership rule: only health-gas writes the health
// spreadsheet). There is no Withings-only sheet. The request is JSON:
//   { action: 'withings_measurements', token: '...',
//     measurements: [{ measured_at: '2026-12-06T20:56:00+09:00',
//       weight_kg: 89.8, bmi: 31.4, body_fat_percent: null, ...,
//       source: 'Withings Body Comp' }] }
// Authentication is the WITHINGS_INGEST_TOKEN script property and
// fails closed: while it is unset, or the token mismatches, every
// request is refused (the same scheme as the weekly RSS token). The
// token is never echoed into a response or a log.
//
// Rows are keyed by the measured_at instant plus the Withings
// source, so reposting the same measurement is idempotent and a
// TANITA row at the same instant is never overwritten. Columns that
// body_composition does not have yet (heart rate, vascular age,
// pulse wave velocity, nerve health score, bone mass, notes,
// updated_at) are appended to the header row on first use; existing
// columns and rows are left as they are. An existing row is merged,
// not replaced:
// a non-null incoming value overwrites, while null/missing keeps the
// stored value, so body-composition fields that arrive later fill in
// without a weight-only repost erasing them. measured_at and
// updated_at are stored as ISO strings (plain-text format set before
// writing), never as Date cells; numeric fields are stored as real
// numbers, with null/missing as empty cells.

// The action name is part of the request format the home server
// already sends, so it stays as it is even though the sheet is gone.
const WITHINGS_ACTION = 'withings_measurements';
const WITHINGS_TARGET_SHEET_NAME = 'body_composition';
const WITHINGS_TOKEN_PROPERTY = 'WITHINGS_INGEST_TOKEN';
const WITHINGS_DEFAULT_SOURCE = 'Withings Body Comp';
const WITHINGS_MEASUREMENT_TYPE = 'Withings Body Comp';
// The body_composition header as it exists for the TANITA rows. A
// sheet missing any of these is not the sheet this endpoint expects
// and is left untouched (409), like the old header check.
const BODY_COMPOSITION_HEADERS = [
  'date',
  'date_precision',
  'measurement_type',
  'weight_kg',
  'bmi',
  'body_fat_percent',
  'fat_mass_kg',
  'muscle_mass_kg',
  'lean_mass_kg',
  'body_water_kg',
  'protein_mass_kg',
  'estimated_bone_mass_kg',
  'basal_metabolic_rate_kcal',
  'visceral_fat_level',
  'smi',
  'leg_muscle_score',
  'height_cm',
  'registered_height_cm',
  'waist_cm',
  'clothing_weight_kg',
  'measured_at',
  'source',
  'athlete_index',
  'appendicular_skeletal_muscle_mass_kg',
  'asm_bw_ratio',
  'mm_h2',
];
// Withings-only fields body_composition has no column for yet. They
// are appended to the header row in this order when missing.
// bone_mass_kg is deliberately its own column: it is not the TANITA
// estimated_bone_mass_kg.
const WITHINGS_EXTRA_HEADERS = [
  'heart_rate_bpm',
  'vascular_age_years',
  'pulse_wave_velocity_m_s',
  'nerve_health_score',
  'bone_mass_kg',
  'notes',
  'updated_at',
];
// Numeric fields in header order, with the plausible range for each.
// The minimum is exclusive unless minInclusive is set; a value outside
// the range is a deformed measurement and rejects the whole batch.
const WITHINGS_NUMERIC_FIELDS_ = [
  { name: 'weight_kg', min: 0, max: 500 },
  { name: 'bmi', min: 0, max: 100 },
  { name: 'body_fat_percent', min: 0, max: 100 },
  { name: 'fat_mass_kg', min: 0, max: 500 },
  { name: 'visceral_fat_level', min: 0, max: 100 },
  { name: 'lean_mass_kg', min: 0, max: 500 },
  { name: 'body_water_kg', min: 0, max: 500 },
  { name: 'bone_mass_kg', min: 0, max: 50 },
  { name: 'muscle_mass_kg', min: 0, max: 500 },
  { name: 'heart_rate_bpm', min: 20, max: 250, minInclusive: true },
  { name: 'vascular_age_years', min: 0, max: 120 },
  { name: 'pulse_wave_velocity_m_s', min: 0, max: 30 },
  { name: 'nerve_health_score', min: 0, max: 100, minInclusive: true },
];
const WITHINGS_MAX_BATCH = 100;
const WITHINGS_MAX_BODY_CHARS = 262144;
const WITHINGS_MAX_SOURCE_CHARS = 100;
const WITHINGS_MAX_NOTES_CHARS = 500;
// Columns stored as plain text. Formatting them '@' before
// setValues keeps ISO strings from becoming Date cells, keeps the
// date key a string, and keeps a leading '=' in source/notes from
// becoming a formula.
const WITHINGS_TEXT_FIELDS_ = [
  'date',
  'date_precision',
  'measurement_type',
  'measured_at',
  'source',
  'updated_at',
  'notes',
];

const withingsError_ = (status, message) => {
  const error = new Error(message);
  error.status = status;
  return error;
};

// An ISO 8601 datetime with an explicit offset (Z or ±HH:MM). The
// components are checked individually because Date.parse silently
// rolls an unreal date such as 2026-02-30 over into March.
const parseWithingsMeasuredAt_ = value => {
  if (typeof value !== 'string') {
    return null;
  }
  const text = value.trim();
  const match = text.match(
    /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d{1,3})?)?(Z|[+-]\d{2}:\d{2})$/
  );
  if (!match || !isRealDateKey_(text.slice(0, 10))) {
    return null;
  }
  const hour = Number(match[4]);
  const minute = Number(match[5]);
  const second = match[6] === undefined ? 0 : Number(match[6]);
  if (hour > 23 || minute > 59 || second > 59) {
    return null;
  }
  if (match[7] !== 'Z') {
    const offsetHour = Number(match[7].slice(1, 3));
    const offsetMinute = Number(match[7].slice(4, 6));
    if (offsetHour > 14 || offsetMinute > 59 || (offsetHour === 14 && offsetMinute !== 0)) {
      return null;
    }
  }
  const ms = Date.parse(text);
  return Number.isFinite(ms) ? { text, ms } : null;
};

const normalizeWithingsMeasurement_ = (item, index, nowMs) => {
  const invalid = field =>
    withingsError_(400, `measurements[${index}].${field} is invalid`);
  if (!item || typeof item !== 'object' || Array.isArray(item)) {
    throw withingsError_(400, `measurements[${index}] is invalid`);
  }
  const allowed = new Set([
    'measured_at',
    'source',
    'notes',
    ...WITHINGS_NUMERIC_FIELDS_.map(field => field.name),
  ]);
  if (Object.keys(item).some(key => !allowed.has(key))) {
    throw withingsError_(400, `measurements[${index}] has an unknown field`);
  }
  const measured = parseWithingsMeasuredAt_(item.measured_at);
  // A day of slack for clock skew; anything further out, or before
  // 2000, is a scraping artifact rather than a measurement.
  if (!measured || measured.ms < Date.UTC(2000, 0, 1) || measured.ms > nowMs + 24 * 60 * 60 * 1000) {
    throw invalid('measured_at');
  }
  const values = {};
  let numericCount = 0;
  WITHINGS_NUMERIC_FIELDS_.forEach(field => {
    const raw = item[field.name];
    if (raw === null || raw === undefined || (typeof raw === 'string' && raw.trim() === '')) {
      values[field.name] = null;
      return;
    }
    // JSON numbers and numeric strings only: a bare Number() would
    // invent measurements out of booleans and arrays.
    const num =
      typeof raw === 'number' ? raw : typeof raw === 'string' ? normalizedNumberValue_(raw) : null;
    const belowMin = field.minInclusive ? num < field.min : num <= field.min;
    if (num === null || !Number.isFinite(num) || belowMin || num > field.max) {
      throw invalid(field.name);
    }
    values[field.name] = num;
    numericCount += 1;
  });
  if (numericCount === 0) {
    throw withingsError_(400, `measurements[${index}] has no measurement values`);
  }
  // A component mass cannot exceed the total weight it is part of.
  if (values.weight_kg !== null) {
    ['fat_mass_kg', 'lean_mass_kg', 'body_water_kg', 'bone_mass_kg', 'muscle_mass_kg'].forEach(
      name => {
        if (values[name] !== null && values[name] > values.weight_kg) {
          throw invalid(name);
        }
      }
    );
  }
  const textField = (name, maxChars) => {
    const raw = item[name];
    if (raw === null || raw === undefined || (typeof raw === 'string' && raw.trim() === '')) {
      return '';
    }
    if (typeof raw !== 'string' || raw.trim().length > maxChars) {
      throw invalid(name);
    }
    return raw.trim();
  };
  return {
    measuredAt: measured.text,
    measuredMs: measured.ms,
    values,
    // '' means "not provided": the merge keeps the stored value, and
    // an insert falls back to the default source / empty notes.
    source: textField('source', WITHINGS_MAX_SOURCE_CHARS),
    notes: textField('notes', WITHINGS_MAX_NOTES_CHARS),
  };
};

// Validates the batch and merges duplicate instants within it (later
// non-null values win), so inserted + updated counts unique rows.
const normalizeWithingsBatch_ = (measurements, nowMs) => {
  if (!Array.isArray(measurements) || measurements.length === 0) {
    throw withingsError_(400, 'measurements must be a non-empty array');
  }
  if (measurements.length > WITHINGS_MAX_BATCH) {
    throw withingsError_(400, `measurements exceeds the batch limit of ${WITHINGS_MAX_BATCH}`);
  }
  const byMs = new Map();
  measurements.forEach((item, index) => {
    const measurement = normalizeWithingsMeasurement_(item, index, nowMs);
    const existing = byMs.get(measurement.measuredMs);
    if (!existing) {
      byMs.set(measurement.measuredMs, measurement);
      return;
    }
    WITHINGS_NUMERIC_FIELDS_.forEach(field => {
      if (measurement.values[field.name] !== null) {
        existing.values[field.name] = measurement.values[field.name];
      }
    });
    if (measurement.source) {
      existing.source = measurement.source;
    }
    if (measurement.notes) {
      existing.notes = measurement.notes;
    }
  });
  return [...byMs.values()];
};

// Returns the body_composition sheet, its current values and the
// header row, creating the sheet (or initializing an empty one) with
// the full header when needed. Missing Withings-only columns are
// appended to the header row; existing columns keep their order and
// existing rows are not touched. A sheet whose header lacks any of
// the expected body_composition columns (or repeats one) is left
// untouched and reported as an error instead of being overwritten.
const ensureBodyCompositionSheet_ = () => {
  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(WITHINGS_TARGET_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(WITHINGS_TARGET_SHEET_NAME);
  }
  const values = sheet.getDataRange().getValues();
  const isEmpty =
    values.length === 0 ||
    values.every(
      row => !Array.isArray(row) || row.every(cell => cell === '' || cell === null || cell === undefined)
    );
  if (isEmpty) {
    const header = [...BODY_COMPOSITION_HEADERS, ...WITHINGS_EXTRA_HEADERS];
    WITHINGS_TEXT_FIELDS_.forEach(name =>
      sheet.getRange(1, header.indexOf(name) + 1, 1, 1).setNumberFormat('@')
    );
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    return { sheet, values: [header], header };
  }
  const rawHeader = Array.isArray(values[0]) ? values[0] : [];
  let headerLength = rawHeader.length;
  while (
    headerLength > 0 &&
    (rawHeader[headerLength - 1] === '' ||
      rawHeader[headerLength - 1] === null ||
      rawHeader[headerLength - 1] === undefined)
  ) {
    headerLength -= 1;
  }
  const header = rawHeader.slice(0, headerLength);
  const headerOk =
    header.every(name => typeof name === 'string' && name !== '') &&
    new Set(header).size === header.length &&
    BODY_COMPOSITION_HEADERS.every(name => header.includes(name));
  if (!headerOk) {
    throw withingsError_(409, 'body_composition header mismatch');
  }
  const missing = WITHINGS_EXTRA_HEADERS.filter(name => !header.includes(name));
  if (missing.length > 0) {
    sheet.getRange(1, header.length + 1, 1, missing.length).setValues([missing]);
    header.push(...missing);
    values[0] = header;
  }
  return { sheet, values, header };
};

const withingsRowMeasuredMs_ = cell => {
  if (cell instanceof Date) {
    return cell.getTime();
  }
  const parsed = parseWithingsMeasuredAt_(cell);
  return parsed ? parsed.ms : NaN;
};

// A row this endpoint owns: identified by measurement_type or by a
// Withings source, so a TANITA row at the same instant is never
// merged into.
const isWithingsRow_ = (row, header) => {
  const type = row[header.indexOf('measurement_type')];
  const source = row[header.indexOf('source')];
  return (
    type === WITHINGS_MEASUREMENT_TYPE ||
    (typeof source === 'string' && source.startsWith('Withings'))
  );
};

// Builds the body_composition row for one measurement, merging into
// the existing row when there is one (see the section comment for
// the merge rule). Columns are addressed by header name, so the
// existing column order is preserved whatever it is.
const buildWithingsRow_ = (measurement, existingRow, updatedAtIso, header) => {
  const row = header.map((unused, index) => {
    const cell = existingRow ? existingRow[index] : '';
    return cell === null || cell === undefined ? '' : cell;
  });
  const set = (name, value) => {
    row[header.indexOf(name)] = value;
  };
  // The JST calendar date containing the instant.
  set('date', new Date(measurement.measuredMs + 9 * 60 * 60 * 1000).toISOString().slice(0, 10));
  set('date_precision', '日まで確定');
  set('measurement_type', WITHINGS_MEASUREMENT_TYPE);
  // Keep the stored measured_at representation (usually +09:00) when
  // the same instant is reposted in another offset; a Date cell or a
  // blank is replaced by the incoming ISO string.
  const measuredAtIndex = header.indexOf('measured_at');
  if (typeof row[measuredAtIndex] !== 'string' || row[measuredAtIndex] === '') {
    row[measuredAtIndex] = measurement.measuredAt;
  }
  WITHINGS_NUMERIC_FIELDS_.forEach(field => {
    if (measurement.values[field.name] !== null) {
      set(field.name, measurement.values[field.name]);
    }
  });
  const sourceIndex = header.indexOf('source');
  if (measurement.source) {
    row[sourceIndex] = measurement.source;
  } else if (row[sourceIndex] === '') {
    row[sourceIndex] = WITHINGS_DEFAULT_SOURCE;
  }
  set('updated_at', updatedAtIso);
  if (measurement.notes) {
    set('notes', measurement.notes);
  }
  return row;
};

const ingestWithingsMeasurements_ = measurements => {
  const updatedAtIso = new Date().toISOString();
  const { sheet, values, header } = ensureBodyCompositionSheet_();
  const measuredAtIndex = header.indexOf('measured_at');
  const rowIndexByMs = new Map();
  values.forEach((row, index) => {
    if (index === 0 || !Array.isArray(row) || !isWithingsRow_(row, header)) {
      return;
    }
    const ms = withingsRowMeasuredMs_(row[measuredAtIndex]);
    if (Number.isFinite(ms) && !rowIndexByMs.has(ms)) {
      rowIndexByMs.set(ms, index);
    }
  });
  const updates = [];
  const inserts = [];
  measurements.forEach(measurement => {
    const rowIndex = rowIndexByMs.get(measurement.measuredMs);
    if (rowIndex === undefined) {
      inserts.push(buildWithingsRow_(measurement, null, updatedAtIso, header));
    } else {
      updates.push({
        rowNumber: rowIndex + 1,
        row: buildWithingsRow_(measurement, values[rowIndex], updatedAtIso, header),
      });
    }
  });
  const insertStartRow = values.length + 1;
  WITHINGS_TEXT_FIELDS_.forEach(name => {
    const col = header.indexOf(name) + 1;
    updates.forEach(update => sheet.getRange(update.rowNumber, col, 1, 1).setNumberFormat('@'));
    if (inserts.length > 0) {
      sheet.getRange(insertStartRow, col, inserts.length, 1).setNumberFormat('@');
    }
  });
  updates.forEach(update =>
    sheet.getRange(update.rowNumber, 1, 1, header.length).setValues([update.row])
  );
  if (inserts.length > 0) {
    sheet.getRange(insertStartRow, 1, inserts.length, header.length).setValues(inserts);
  }
  invalidateCachedJson_(`sheetcache:${WITHINGS_TARGET_SHEET_NAME}`);
  invalidateCachedJson_(PAYLOAD_CACHE_KEY);
  return { inserted: inserts.length, updated: updates.length };
};

const handleWithingsPost_ = e => {
  try {
    const contents =
      e && e.postData && typeof e.postData.contents === 'string' ? e.postData.contents : '';
    if (!contents || contents.length > WITHINGS_MAX_BODY_CHARS) {
      throw withingsError_(400, 'invalid request body');
    }
    let payload;
    try {
      payload = JSON.parse(contents);
    } catch (parseError) {
      throw withingsError_(400, 'invalid JSON body');
    }
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) {
      throw withingsError_(400, 'invalid request body');
    }
    if (payload.action !== WITHINGS_ACTION) {
      throw withingsError_(400, 'unknown action');
    }
    const expected = getScriptProperty_(WITHINGS_TOKEN_PROPERTY);
    if (!expected || typeof payload.token !== 'string' || payload.token !== expected) {
      throw withingsError_(403, 'invalid token');
    }
    if (Object.keys(payload).some(key => !['action', 'token', 'measurements'].includes(key))) {
      throw withingsError_(400, 'unknown field');
    }
    const measurements = normalizeWithingsBatch_(payload.measurements, Date.now());
    // Serialize the read-modify-write so two overlapping posts cannot
    // both insert the same instant.
    let lock = null;
    let lockAcquired = false;
    if (typeof LockService !== 'undefined' && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      lockAcquired = lock.tryLock(30000);
      if (!lockAcquired) {
        throw withingsError_(409, 'busy');
      }
    }
    let result;
    try {
      result = ingestWithingsMeasurements_(measurements);
    } finally {
      if (lockAcquired) {
        lock.releaseLock();
      }
    }
    return createJsonOutput({
      ok: true,
      action: WITHINGS_ACTION,
      received: payload.measurements.length,
      inserted: result.inserted,
      updated: result.updated,
    });
  } catch (error) {
    if (error && error.status) {
      return createJsonOutput({ ok: false, status: error.status, error: error.message });
    }
    return createJsonOutput({ ok: false, status: 500, error: 'internal error' });
  }
};

const handleAppleHealthPost_ = e => {
  const params = (e && e.parameter) || {};
  if (!appleHealthAuthorized_(params)) {
    return createJsonOutput({ ok: false, status: 401, error: 'unauthorized' });
  }
  try {
    const bodyText = (e && e.postData && e.postData.contents) || '';
    markAppleHealthSent_(parseAppleHealthMarkIds_(bodyText));
    return createJsonOutput({ ok: true });
  } catch (err) {
    return createJsonOutput({
      ok: false,
      status: 502,
      error: 'mark failed: ' + (err && err.message ? err.message : String(err)),
    });
  }
};

// --- Apple Health import (action=apple_health) ------------------------
// Apple Health (HealthKit) has no server API, so an iOS Shortcut pulls
// unsent measurements from here and logs them on the phone:
//   GET  /exec?action=apple_health&token=...  -> {"samples":[...]}
//   POST /exec?action=apple_health&token=...  body {"ids":[...]}
//        -> {"ok":true}  (marks those samples as sent)
// The Shortcut logs one sample, then immediately POSTs that one id, so
// a mid-run stop can duplicate at most the last sample. Marking is
// idempotent and unknown ids are ignored. GET never marks anything.
// Token-gated by the APPLE_HEALTH_TOKEN script property, failing
// closed while unset. Apps Script cannot set an HTTP status code, so
// refusals carry the status in the JSON body, like weekly_rss.
// Sent ids live in the apple_health_sent sheet (never exposed via
// SHEET_NAMES). All history is in scope: every body_composition
// measurement and every sleep_estimates row not yet marked sent is
// served, oldest first, capped per GET with the remaining count.

const APPLE_HEALTH_TOKEN_PROPERTY = 'APPLE_HEALTH_TOKEN';
const APPLE_HEALTH_SENT_SHEET_NAME = 'apple_health_sent';
const APPLE_HEALTH_SENT_HEADERS = ['id', 'marked_at'];
const APPLE_HEALTH_LIMIT = 200;
// Only the four agreed types are ever served; an unknown type would
// stall the Shortcut. Values are range-checked here because a bad
// sample would stop the Shortcut at the same place on every run.
// bodyFatPercentage is a percent (24.5), never a ratio (0.245).
const APPLE_HEALTH_FIELDS_ = [
  { type: 'weight', column: 'weight_kg', unit: 'kg', min: 10, max: 500 },
  { type: 'bodyFatPercentage', column: 'body_fat_percent', unit: '%', min: 1, max: 75 },
  { type: 'leanBodyMass', column: 'lean_mass_kg', unit: 'kg', min: 10, max: 200 },
  { type: 'bmi', column: 'bmi', unit: 'count', min: 10, max: 80 },
];

// Measurement datetime as ISO8601 with timezone. measured_at /
// datetime cells already carry one; a bare date means midnight JST.
// Month-only dates ("2018-09") and anything unparseable yield null.
export const appleHealthDatetime_ = row => {
  const candidates = [row && row.measured_at, row && row.datetime, row && row.date];
  for (const candidate of candidates) {
    if (typeof candidate !== 'string') {
      continue;
    }
    const text = candidate.trim();
    const datePart = text.slice(0, 10);
    if (!isRealDateKey_(datePart)) {
      continue;
    }
    if (text.length === 10) {
      return datePart + 'T00:00:00+09:00';
    }
    const match = text.match(
      /^(\d{4}-\d{2}-\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?(Z|[+-]\d{2}:\d{2})?$/
    );
    if (!match) {
      continue;
    }
    const normalized =
      match[1] + 'T' + match[2] + ':' + match[3] + ':' + (match[4] || '00') +
      (match[5] || '+09:00');
    if (Number.isFinite(Date.parse(normalized))) {
      return normalized;
    }
  }
  return null;
};

// Pure row -> samples conversion for one source sheet. The id is
// stable across requests until marked: source + datetime + type.
export const appleHealthSamplesFromRows_ = (rows, source) => {
  if (!Array.isArray(rows)) {
    return [];
  }
  const samples = [];
  rows.forEach(row => {
    if (!row || typeof row !== 'object') {
      return;
    }
    const datetime = appleHealthDatetime_(row);
    if (!datetime) {
      return;
    }
    APPLE_HEALTH_FIELDS_.forEach(field => {
      const value = weeklyRssNum_(row[field.column]);
      if (value === null || value < field.min || value > field.max) {
        return;
      }
      samples.push({
        id: source + ':' + datetime + ':' + field.type,
        type: field.type,
        value,
        unit: field.unit,
        datetime,
      });
    });
  });
  return samples;
};

const appleHealthSort_ = samples =>
  samples.sort((a, b) => {
    const diff = Date.parse(a.datetime) - Date.parse(b.datetime);
    return diff !== 0 ? diff : a.id < b.id ? -1 : 1;
  });

// Pure assembly: since-filtered, sent-filtered, datetime
// ascending, capped. Withings measurements live in body_composition
// now, so that is the only source. Sent ids recorded under the old
// withings_measurements prefix still count as sent for the same
// datetime and type, so nothing is served twice after the move.

// Estimated sleep rows -> samples. date is the wake-up date and
// sleep_start_est / sleep_end_est are HH:MM within the 20:00-08:00
// window, so an evening start belongs to the previous day. Rows
// whose interval is unparseable, non-positive, or over 16 hours are
// skipped.
export const appleHealthSleepSamplesFromRows_ = rows => {
  if (!Array.isArray(rows)) {
    return [];
  }
  const samples = [];
  rows.forEach(row => {
    if (!row || typeof row !== 'object' || !isRealDateKey_(String(row.date || ''))) {
      return;
    }
    // Multiple intervals: one sample per interval when the
    // intervals JSON column is present and valid.
    let intervals = null;
    try { intervals = JSON.parse(String(row.intervals || '')); } catch (e) { intervals = null; }
    if (Array.isArray(intervals) && intervals.length) {
      const iso = ms => new Date(ms + 9 * 3600000).toISOString().slice(0, 19) + '+09:00';
      let valid = 0;
      intervals.forEach(iv => {
        const startMs = Date.parse(iv && iv.start);
        const endMs = Date.parse(iv && iv.end);
        const minutes = Math.round((endMs - startMs) / 60000);
        if (!Number.isFinite(startMs) || !Number.isFinite(endMs) || minutes <= 0 || minutes > 960) return;
        valid += 1;
        samples.push({
          id: 'sleep_estimates:' + row.date + ':sleep:' + iso(startMs),
          type: 'sleep', value: minutes, unit: 'min',
          datetime: iso(startMs), endDatetime: iso(endMs),
        });
      });
      if (valid) return;
    }
    const startMatch = String(row.sleep_start_est || '').match(/^(\d{2}):(\d{2})$/);
    const endMatch = String(row.sleep_end_est || '').match(/^(\d{2}):(\d{2})$/);
    if (!startMatch || !endMatch) {
      return;
    }
    const startHour = Number(startMatch[1]);
    const endHour = Number(endMatch[1]);
    if (startHour > 23 || endHour > 23 || Number(startMatch[2]) > 59 || Number(endMatch[2]) > 59) {
      return;
    }
    const wakeMs = Date.parse(row.date + 'T00:00:00+09:00');
    const startMs =
      wakeMs + (startHour >= 12 ? -86400000 : 0) +
      (startHour * 60 + Number(startMatch[2])) * 60000;
    const endMs = wakeMs + (endHour * 60 + Number(endMatch[2])) * 60000;
    const minutes = Math.round((endMs - startMs) / 60000);
    if (minutes <= 0 || minutes > 960) {
      return;
    }
    const iso = ms => new Date(ms + 9 * 3600000).toISOString().slice(0, 19) + '+09:00';
    samples.push({
      id: 'sleep_estimates:' + row.date + ':sleep',
      type: 'sleep',
      value: minutes,
      unit: 'min',
      datetime: iso(startMs),
      endDatetime: iso(endMs),
    });
  });
  return samples;
};

// Blood pressure rows -> paired samples. lab_results stores systolic
// and diastolic as separate rows; pair them by date + source, taking
// the measurement time from the source note ("H:MM測定") when present.
export const appleHealthBloodPressureSamplesFromRows_ = rows => {
  if (!Array.isArray(rows)) return [];
  const groups = new Map();
  rows.forEach(row => {
    if (!row || typeof row !== 'object' || !isRealDateKey_(String(row.date || ''))) return;
    if (row.item !== '最高血圧' && row.item !== '最低血圧') return;
    const value = weeklyRssNum_(row.value);
    if (value === null) return;
    const key = row.date + '|' + String(row.source || '');
    if (!groups.has(key)) groups.set(key, { date: row.date, source: String(row.source || '') });
    const g = groups.get(key);
    if (row.item === '最高血圧' && g.systolic === undefined) g.systolic = value;
    if (row.item === '最低血圧' && g.diastolic === undefined) g.diastolic = value;
  });
  const samples = [];
  groups.forEach(g => {
    if (g.systolic === undefined || g.diastolic === undefined) return;
    if (g.systolic < 60 || g.systolic > 260 || g.diastolic < 30 || g.diastolic > 180) return;
    if (g.systolic <= g.diastolic) return;
    const m = g.source.match(/(\d{1,2}):(\d{2})測定/);
    const time = m && Number(m[1]) <= 23 && Number(m[2]) <= 59
      ? String(m[1]).padStart(2, '0') + ':' + m[2] + ':00'
      : '00:00:00';
    const datetime = g.date + 'T' + time + '+09:00';
    samples.push({ id: 'lab_results:' + datetime + ':bloodPressure', type: 'bloodPressure', value: g.systolic, diastolic: g.diastolic, unit: 'mmHg', datetime });
  });
  return samples;
};

export const buildAppleHealthSamples_ = (data, sentIds) => {
  const sent = new Set(sentIds || []);
  (sentIds || []).forEach(id => {
    if (typeof id === 'string' && id.startsWith('withings_measurements:')) {
      sent.add('body_composition:' + id.slice('withings_measurements:'.length));
    }
  });
  const all = [
    ...appleHealthSamplesFromRows_(data && data.body_composition, 'body_composition'),
    ...appleHealthSleepSamplesFromRows_(data && data.sleep_estimates),
    ...appleHealthBloodPressureSamplesFromRows_(data && data.lab_results),
  ];
  const unsent = appleHealthSort_(all.filter(sample => {
    if (sent.has(sample.id)) return false;
    // A date already sent in the old single-interval form must not
    // be resent as multiple intervals.
    const m = sample.id.match(/^(sleep_estimates:\d{4}-\d{2}-\d{2}:sleep):/);
    return !(m && sent.has(m[1]));
  }));
  return { samples: unsent.slice(0, APPLE_HEALTH_LIMIT), remaining: unsent.length };
};

// Pure POST body parsing: {"ids":[...]}. Anything else yields no ids
// (the handler still answers ok, so the Shortcut never stalls).
export const parseAppleHealthMarkIds_ = bodyText => {
  try {
    const parsed = JSON.parse(bodyText || '');
    const ids = Array.isArray(parsed && parsed.ids)
      ? parsed.ids
      : typeof (parsed && parsed.ids) === 'string'
        ? [parsed.ids]
        : [];
    return [...new Set(ids.map(id => String(id || '').trim()).filter(Boolean))];
  } catch (error) {
    return [];
  }
};

const appleHealthAuthorized_ = params => {
  const expected = getScriptProperty_(APPLE_HEALTH_TOKEN_PROPERTY);
  return Boolean(expected && params && params.token && params.token === expected);
};

const readAppleHealthSentIds_ = () => {
  const sheet = getSheet(APPLE_HEALTH_SENT_SHEET_NAME);
  if (!sheet) {
    return [];
  }
  return sheet
    .getDataRange()
    .getValues()
    .slice(1)
    .map(row => String((row && row[0]) || '').trim())
    .filter(Boolean);
};

const markAppleHealthSent_ = ids => {
  if (ids.length === 0) {
    return;
  }
  const spreadsheet = getSpreadsheet();
  let sheet = spreadsheet.getSheetByName(APPLE_HEALTH_SENT_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(APPLE_HEALTH_SENT_SHEET_NAME);
    sheet.appendRow(APPLE_HEALTH_SENT_HEADERS);
  }
  const existing = new Set(readAppleHealthSentIds_());
  const nowIso = new Date().toISOString();
  const rows = ids.filter(id => !existing.has(id)).map(id => [id, nowIso]);
  if (rows.length > 0) {
    sheet
      .getRange(sheet.getLastRow() + 1, 1, rows.length, APPLE_HEALTH_SENT_HEADERS.length)
      .setValues(rows);
  }
};

const serveAppleHealthGet_ = params => {
  if (!appleHealthAuthorized_(params)) {
    return createJsonOutput({ ok: false, status: 401, error: 'unauthorized' });
  }
  try {
    const data = {
      body_composition: readSheetObjects_('body_composition') || [],
      sleep_estimates: readSheetObjects_('sleep_estimates') || [],
      lab_results: readSheetObjects_('lab_results') || [],
    };
    return createJsonOutput(buildAppleHealthSamples_(data, readAppleHealthSentIds_()));
  } catch (err) {
    return createJsonOutput({
      ok: false,
      status: 502,
      error: 'samples unavailable: ' + (err && err.message ? err.message : String(err)),
    });
  }
};


// --- StatusBoard summary (action=statusboard_summary) -----------------
// Read-only summary for the StatusBoard widget:
//   GET /exec?action=statusboard_summary&token=<redacted>
//     -> {"ok":true,"weightDeltaKg":-0.3,
//         "weightAsOf":"2030-01-02T07:30:00+09:00",
//         "sleepMinutes":390,"sleepAsOf":"2030-01-02",
//         "stepsPreviousDay":12345,"stepsAsOf":"2030-01-01"}
// weightDeltaKg is the latest body_composition weight minus the
// previous measurement's weight (rounded to 0.1 kg); the weight
// itself is never returned. sleepMinutes / sleepAsOf are the latest
// sleep_estimates row's duration_minutes_est and its wake-up date
// (an estimate, as the sheet name says). stepsPreviousDay /
// stepsAsOf are the latest completed steps row before today
// (Asia/Tokyo): today's row is still partial, so it never counts
// as the previous day, and a row marked partial is skipped too.
// Fields with no usable data
// are null. Token-gated by the STATUSBOARD_TOKEN script property,
// failing closed while unset; this token grants nothing else, and
// owner/share sessions do not substitute for it. Authentication
// failure (and any internal failure) returns {"ok":false} only.

const STATUSBOARD_TOKEN_PROPERTY = 'STATUSBOARD_TOKEN';

const statusboardJstIso_ = ms =>
  new Date(ms + 9 * 3600000).toISOString().slice(0, 19) + '+09:00';

// Pure summary assembly from sheet rows in the shape
// readSheetObjects_ returns.
export const buildStatusboardSummary_ = (data, todayKey) => {
  const measurements = (Array.isArray(data && data.body_composition)
    ? data.body_composition
    : []
  )
    .map((row, index) => {
      const weightKg = row ? weeklyRssNum_(row.weight_kg) : null;
      const datetime = row ? appleHealthDatetime_(row) : null;
      return {
        index,
        weightKg,
        atMs: datetime ? Date.parse(datetime) : NaN,
      };
    })
    .filter(
      m =>
        m.weightKg !== null &&
        m.weightKg >= 10 &&
        m.weightKg <= 500 &&
        Number.isFinite(m.atMs)
    )
    .sort((a, b) => a.atMs - b.atMs || a.index - b.index);
  const latest = measurements.length
    ? measurements[measurements.length - 1]
    : null;
  // The previous measurement must be strictly earlier: two rows at
  // the same instant (e.g. TANITA and Withings) are not a change.
  const previous = latest
    ? [...measurements].reverse().find(m => m.atMs < latest.atMs) || null
    : null;
  let weightDeltaKg = null;
  if (latest && previous) {
    weightDeltaKg = Math.round((latest.weightKg - previous.weightKg) * 10) / 10;
    if (weightDeltaKg === 0) {
      weightDeltaKg = 0; // never -0
    }
  }

  let sleep = null;
  (Array.isArray(data && data.sleep_estimates) ? data.sleep_estimates : [])
    .forEach(row => {
      if (!row) {
        return;
      }
      const date = weeklyRssDate10_(row.date);
      const minutes = weeklyRssCount_(row.duration_minutes_est);
      if (!isRealDateKey_(date) || minutes === null || minutes <= 0 || minutes > 960) {
        return;
      }
      // Latest wake-up date wins; a duplicated date keeps its last row.
      if (!sleep || date >= sleep.date) {
        sleep = { date, minutes: Math.round(minutes) };
      }
    });

  let steps = null;
  if (isRealDateKey_(todayKey)) {
    (Array.isArray(data && data.steps) ? data.steps : [])
      .forEach(row => {
        if (!row) {
          return;
        }
        const date = weeklyRssDate10_(row.date);
        const count = weeklyRssCount_(row.steps);
        const partial =
          typeof row.completeness === 'string' &&
          row.completeness.includes('途中');
        if (
          !isRealDateKey_(date) ||
          date >= todayKey ||
          count === null ||
          count > 200000 ||
          partial
        ) {
          return;
        }
        // Latest completed day before today wins; a duplicated
        // date keeps its last row.
        if (!steps || date >= steps.date) {
          steps = { date, count: Math.round(count) };
        }
      });
  }

  return {
    ok: true,
    weightDeltaKg,
    weightAsOf: latest ? statusboardJstIso_(latest.atMs) : null,
    sleepMinutes: sleep ? sleep.minutes : null,
    sleepAsOf: sleep ? sleep.date : null,
    stepsPreviousDay: steps ? steps.count : null,
    stepsAsOf: steps ? steps.date : null,
  };
};

const serveStatusboardSummary_ = params => {
  const expected = getScriptProperty_(STATUSBOARD_TOKEN_PROPERTY);
  if (!expected || !params || !params.token || params.token !== expected) {
    return createJsonOutput({ ok: false });
  }
  try {
    return createJsonOutput(
      buildStatusboardSummary_(
        {
          body_composition: readSheetObjects_('body_composition') || [],
          sleep_estimates: readSheetObjects_('sleep_estimates') || [],
          steps: readSheetObjects_('steps') || [],
        },
        statusboardJstIso_(Date.now()).slice(0, 10)
      )
    );
  } catch (err) {
    return createJsonOutput({ ok: false });
  }
};

// Single doPost entry point: query-string actions (apple_health) and
// JSON-body actions (withings_measurements) share the web app.
export function doPost(e) {
  try {
    const params = (e && e.parameter) || {};
    if (params.action === 'apple_health') {
      return handleAppleHealthPost_(e);
    }
    if (params.action) {
      return createJsonOutput({ ok: false, status: 404, error: 'unknown action' });
    }
    return handleWithingsPost_(e);
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

// --- Work hours (presence-gas import) --------------------------------
// presence-gas keeps presence events for only 90 days, so every
// morning the previous day's events are imported and the net time at
// work (place=work) is stored as one row of the work_hours sheet:
// the sum of arrive->leave stays (a midday leave/arrive pair, e.g. a
// lunch break, splits the stay instead of bridging it). A day whose
// events cannot be paired completely is stored as 未確定 with no
// minutes, never as a guessed value; a day with no work events is
// 記録なし. The presence URL and API token live in the script
// properties PRESENCE_GAS_URL / PRESENCE_API_TOKEN, never in code.
// When the fetch fails the sheet is left untouched (missing day).

const WORK_HOURS_SHEET_NAME = 'work_hours';
const WORK_HOURS_HEADERS = [
  'date',
  'net_work_minutes',
  'status',
  'first_arrive',
  'last_leave',
  'pair_count',
  'source',
  'updated_at',
  'notes',
];
const PRESENCE_PERSON = 'freddiefujiwara';
const JST_OFFSET_MS = 9 * 60 * 60 * 1000;

const jstDateKey_ = ms => new Date(ms + JST_OFFSET_MS).toISOString().slice(0, 10);
const jstHhmm_ = ms => new Date(ms + JST_OFFSET_MS).toISOString().slice(11, 16);

// presence-gas timestamps may be ISO strings (with or without an
// offset) or epoch milliseconds. Naive strings are read as JST.
export const parsePresenceTimestamp_ = value => {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return value;
  }
  if (typeof value !== 'string') {
    return NaN;
  }
  const text = value.trim();
  if (/^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}(:\d{2})?$/.test(text)) {
    return Date.parse(text.replace(' ', 'T') + '+09:00');
  }
  return Date.parse(text);
};

const PRESENCE_MINUTE_MS = 60 * 1000;

const presenceDayStart_ = dateKey => Date.parse(dateKey + 'T00:00:00+09:00');

// Shared input boundary for both timelines. Scope is applied before
// flicker removal: work considers only the target day, while home
// also needs the events around midnight to infer the starting state.
const preparePresenceEvents_ = (events, place, inScope = () => true) =>
  (events || [])
    .map(ev => ({
      at: parsePresenceTimestamp_(ev && ev.timestamp),
      action: ev && ev.action,
      place: ev && ev.place,
      person: ev && ev.person,
    }))
    .filter(ev => ev.person === PRESENCE_PERSON)
    .filter(ev => ev.place === place && (ev.action === 'arrive' || ev.action === 'leave'))
    .filter(ev => Number.isFinite(ev.at) && inScope(ev.at))
    .sort((a, b) => a.at - b.at);

const presenceSegment_ = (dayStart, startAt, endAt, state) => ({
  startMinute: Math.round((startAt - dayStart) / PRESENCE_MINUTE_MS),
  endMinute: Math.round((endAt - dayStart) / PRESENCE_MINUTE_MS),
  state,
});

const isVisiblePresenceSegment_ = segment => segment.endMinute > segment.startMinute;

// A Wi-Fi drop at home fires leave and arrive within seconds of each
// other (in either order, when the two automations race). Such a
// flicker pair is not a real outing: drop both events before
// summarizing, so a momentary disconnect cannot flip the state for
// the rest of the day. A genuine out-and-back takes longer than the
// window, so it is kept.
const FLICKER_WINDOW_MS = PRESENCE_MINUTE_MS;

const dropFlickerPairs_ = sortedEvents => {
  const kept = [];
  for (let i = 0; i < sortedEvents.length; i += 1) {
    const current = sortedEvents[i];
    const next = sortedEvents[i + 1];
    if (
      next &&
      next.action !== current.action &&
      next.at - current.at <= FLICKER_WINDOW_MS
    ) {
      i += 1;
      continue;
    }
    kept.push(current);
  }
  return kept;
};

// Pure summary of one JST day's work events. Returns the net minutes
// only when every arrive is closed by a leave (status 確定). A
// duplicate arrive while already at work and a stray or duplicate
// leave while away are ignored: they add no information and used to
// mark the whole day 未確定. Besides the totals it returns the
// day's closed stays as segments (minutes from midnight, state
// 'work') so the dashboard can plot the work bands; an unclosed
// arrive contributes no segment.
export const summarizeWorkDay_ = (events, dateKey) => {
  const work = preparePresenceEvents_(events, 'work', at => jstDateKey_(at) === dateKey);
  const stays = dropFlickerPairs_(work);
  if (!stays.length) {
    return { status: '記録なし', netMinutes: null, firstArrive: '', lastLeave: '', pairCount: 0, segments: [] };
  }
  const dayStart = presenceDayStart_(dateKey);
  let openAt = null;
  let pairCount = 0;
  let totalMinutes = 0;
  let firstArrive = '';
  let lastLeave = '';
  const segments = [];
  for (const ev of stays) {
    if (ev.action === 'arrive') {
      if (!firstArrive) {
        firstArrive = jstHhmm_(ev.at);
      }
      if (openAt === null) {
        openAt = ev.at;
      }
    } else {
      if (openAt === null) {
        continue;
      }
      lastLeave = jstHhmm_(ev.at);
      totalMinutes += (ev.at - openAt) / PRESENCE_MINUTE_MS;
      pairCount += 1;
      const seg = presenceSegment_(dayStart, openAt, ev.at, 'work');
      if (isVisiblePresenceSegment_(seg)) {
        segments.push(seg);
      }
      openAt = null;
    }
  }
  const status = openAt === null && pairCount > 0 ? '確定' : '未確定';
  return {
    status,
    netMinutes: status === '確定' ? Math.round(totalMinutes) : null,
    firstArrive,
    lastLeave,
    pairCount,
    segments,
  };
};

const fetchPresenceEvents_ = sinceKey => {
  const base = getScriptProperty_('PRESENCE_GAS_URL');
  const token = getScriptProperty_('PRESENCE_API_TOKEN');
  if (!base || !token) {
    return null;
  }
  const url =
    base +
    '?token=' +
    encodeURIComponent(token) +
    '&person=' +
    PRESENCE_PERSON +
    '&events=1&since=' +
    sinceKey;
  const response = fetchMetered_(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) {
    return null;
  }
  const parsed = JSON.parse(response.getContentText());
  return parsed && Array.isArray(parsed.events) ? parsed.events : null;
};

const ensureWorkHoursSheet_ = () => {
  let sheet = getSheet(WORK_HOURS_SHEET_NAME);
  if (!sheet) {
    sheet = getSpreadsheet().insertSheet(WORK_HOURS_SHEET_NAME);
    sheet.getRange(1, 1, 1, WORK_HOURS_HEADERS.length).setValues([WORK_HOURS_HEADERS]);
  }
  return sheet;
};

const upsertWorkHoursRow_ = (dateKey, summary) => {
  const sheet = ensureWorkHoursSheet_();
  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < values.length; i += 1) {
    const cell = values[i][0];
    const key = cell instanceof Date ? jstDateKey_(cell.getTime()) : String(cell).slice(0, 10);
    if (key === dateKey) {
      rowIndex = i;
      break;
    }
  }
  const row = [
    dateKey,
    summary.netMinutes === null ? '' : summary.netMinutes,
    summary.status,
    summary.firstArrive,
    summary.lastLeave,
    summary.pairCount,
    'presence-gas',
    new Date().toISOString(),
    '',
  ];
  if (rowIndex >= 0) {
    sheet.getRange(rowIndex + 1, 1, 1, row.length).setValues([row]);
  } else {
    sheet.getRange(values.length + 1, 1, 1, row.length).setValues([row]);
  }
};

const WORK_SEGMENTS_SHEET_NAME = 'work_segments';
const WORK_SEGMENTS_HEADERS = [
  'date',
  'start_minute',
  'end_minute',
  'state',
  'minutes',
  'source',
  'updated_at',
];

const ensureWorkSegmentsSheet_ = () => {
  let sheet = getSheet(WORK_SEGMENTS_SHEET_NAME);
  if (!sheet) {
    sheet = getSpreadsheet().insertSheet(WORK_SEGMENTS_SHEET_NAME);
    sheet.getRange(1, 1, 1, WORK_SEGMENTS_HEADERS.length).setValues([WORK_SEGMENTS_HEADERS]);
  }
  return sheet;
};

// Segments for a day are rewritten as a set: the day's old rows are
// deleted and the freshly computed ones appended.
const replaceSegmentRows_ = (sheet, dateKey, segments) => {
  const values = sheet.getDataRange().getValues();
  const staleRows = [];
  for (let i = 1; i < values.length; i += 1) {
    const cell = values[i][0];
    const key = cell instanceof Date ? jstDateKey_(cell.getTime()) : String(cell).slice(0, 10);
    if (key === dateKey) {
      staleRows.push(i + 1);
    }
  }
  staleRows
    .sort((a, b) => b - a)
    .forEach(rowNumber => sheet.deleteRow(rowNumber));
  const nowIso = new Date().toISOString();
  segments.forEach(seg => {
    sheet.appendRow([
      dateKey,
      seg.startMinute,
      seg.endMinute,
      seg.state,
      seg.endMinute - seg.startMinute,
      'presence-gas',
      nowIso,
    ]);
  });
};

export const replaceWorkSegments_ = (dateKey, segments) =>
  replaceSegmentRows_(ensureWorkSegmentsSheet_(), dateKey, segments);

const recordWorkHoursFromEvents_ = (events, dateKey) => {
  const summary = summarizeWorkDay_(events, dateKey);
  upsertWorkHoursRow_(dateKey, summary);
  replaceWorkSegments_(dateKey, summary.segments);
};

// --- Home hours (presence-gas import) --------------------------------
// The same morning import also stores the minutes spent at home
// (place=home) as one row of the home_hours sheet. Unlike work, a
// home stay normally spans midnight, so the state at the start of
// the day is taken from the last home event before it, stays are
// clipped at the day boundaries, and an arrive left open at day end
// is normal (the stay continues into the next day). An event that
// does not change the state (a duplicate arrive while home, a
// duplicate leave while out) is ignored. When the starting state
// cannot be determined, accounting starts at the day's first event
// (the earlier part of the day is simply not covered), the same
// convention the segments below already use. A day with no home
// events in the fetched window is 記録なし.

const HOME_HOURS_SHEET_NAME = 'home_hours';
const HOME_HOURS_HEADERS = [
  'date',
  'home_minutes',
  'status',
  'first_leave',
  'last_arrive',
  'outing_count',
  'source',
  'updated_at',
  'notes',
];

// The most recent pre-midnight event establishes the starting
// state; events from the next day do not appear on today's timeline.
const splitHomeEvents_ = (stableEvents, dayStart, dayEnd) => {
  let initial = null;
  const during = [];
  for (const event of stableEvents) {
    if (event.at < dayStart) {
      initial = event.action;
    } else if (event.at >= dayStart && event.at < dayEnd) {
      during.push(event);
    }
  }
  return { initial, during };
};

// Pure summary of one JST day's home events. Besides the totals it
// returns the day's timeline as segments (minutes from midnight,
// state 'home' or 'out') so the dashboard can show the flow of the
// day. Segments start at the day's first event when the starting
// state is unknown (the earlier part of the day is simply not
// covered).
export const summarizeHomeDay_ = (events, dateKey) => {
  const dayStart = presenceDayStart_(dateKey);
  const dayEnd = dayStart + 24 * 60 * PRESENCE_MINUTE_MS;
  const stable = dropFlickerPairs_(preparePresenceEvents_(events, 'home'));
  const { initial, during } = splitHomeEvents_(stable, dayStart, dayEnd);
  if (initial === null && !during.length) {
    return { status: '記録なし', homeMinutes: null, firstLeave: '', lastArrive: '', outingCount: 0, segments: [] };
  }
  let state = initial === null ? null : initial === 'arrive' ? 'home' : 'out';
  let openAt = state === 'home' ? dayStart : null;
  let segStart = dayStart;
  let totalMinutes = 0;
  let firstLeave = '';
  let lastArrive = '';
  let outingCount = 0;
  const rawSegments = [];
  during.forEach(ev => {
    if (ev.action === 'leave') {
      if (state === 'out') {
        return;
      }
      if (!firstLeave) {
        firstLeave = jstHhmm_(ev.at);
      }
      if (openAt !== null) {
        totalMinutes += (ev.at - openAt) / PRESENCE_MINUTE_MS;
        openAt = null;
      }
      outingCount += 1;
      if (state === 'home') {
        rawSegments.push({ startAt: segStart, endAt: ev.at, state: 'home' });
      }
      state = 'out';
      segStart = ev.at;
    } else {
      if (state === 'home') {
        return;
      }
      lastArrive = jstHhmm_(ev.at);
      openAt = ev.at;
      if (state === 'out') {
        rawSegments.push({ startAt: segStart, endAt: ev.at, state: 'out' });
      }
      state = 'home';
      segStart = ev.at;
    }
  });
  if (openAt !== null) {
    totalMinutes += (dayEnd - openAt) / PRESENCE_MINUTE_MS;
  }
  if (state !== null) {
    rawSegments.push({ startAt: segStart, endAt: dayEnd, state });
  }
  const segments = rawSegments
    .map(({ startAt, endAt, state }) => presenceSegment_(dayStart, startAt, endAt, state))
    .filter(isVisiblePresenceSegment_);
  return {
    status: '確定',
    homeMinutes: Math.round(totalMinutes),
    firstLeave,
    lastArrive,
    outingCount,
    segments,
  };
};

const ensureHomeHoursSheet_ = () => {
  let sheet = getSheet(HOME_HOURS_SHEET_NAME);
  if (!sheet) {
    sheet = getSpreadsheet().insertSheet(HOME_HOURS_SHEET_NAME);
    sheet.getRange(1, 1, 1, HOME_HOURS_HEADERS.length).setValues([HOME_HOURS_HEADERS]);
  }
  return sheet;
};

const upsertHomeHoursRow_ = (dateKey, summary) => {
  const sheet = ensureHomeHoursSheet_();
  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < values.length; i += 1) {
    const cell = values[i][0];
    const key = cell instanceof Date ? jstDateKey_(cell.getTime()) : String(cell).slice(0, 10);
    if (key === dateKey) {
      rowIndex = i;
      break;
    }
  }
  const row = [
    dateKey,
    summary.homeMinutes === null ? '' : summary.homeMinutes,
    summary.status,
    summary.firstLeave,
    summary.lastArrive,
    summary.outingCount,
    'presence-gas',
    new Date().toISOString(),
    '',
  ];
  if (rowIndex >= 0) {
    sheet.getRange(rowIndex + 1, 1, 1, row.length).setValues([row]);
  } else {
    sheet.getRange(values.length + 1, 1, 1, row.length).setValues([row]);
  }
};

const HOME_SEGMENTS_SHEET_NAME = 'home_segments';
const HOME_SEGMENTS_HEADERS = [
  'date',
  'start_minute',
  'end_minute',
  'state',
  'minutes',
  'source',
  'updated_at',
];

const ensureHomeSegmentsSheet_ = () => {
  let sheet = getSheet(HOME_SEGMENTS_SHEET_NAME);
  if (!sheet) {
    sheet = getSpreadsheet().insertSheet(HOME_SEGMENTS_SHEET_NAME);
    sheet.getRange(1, 1, 1, HOME_SEGMENTS_HEADERS.length).setValues([HOME_SEGMENTS_HEADERS]);
  }
  return sheet;
};

export const replaceHomeSegments_ = (dateKey, segments) =>
  replaceSegmentRows_(ensureHomeSegmentsSheet_(), dateKey, segments);

const recordHomeHoursFromEvents_ = (events, dateKey) => {
  const summary = summarizeHomeDay_(events, dateKey);
  upsertHomeHoursRow_(dateKey, summary);
  replaceHomeSegments_(dateKey, summary.segments);
};

// Trigger entry point: records yesterday (JST). A failed fetch leaves
// the day missing rather than writing a guessed row.
function recordYesterdayWorkHours() {
  try {
    recordYesterdayWorkHoursInner_();
  } finally {
    flushUrlFetchCountAtExit_();
  }
}

function recordYesterdayWorkHoursInner_() {
  const yesterdayKey = jstDateKey_(Date.now() - 24 * 60 * 60 * 1000);
  // Home hours need the state at the start of the day, so the fetch
  // reaches two days further back; the work summary only reads the
  // target day's events and is unaffected by the wider window.
  const sinceKey = jstDateKey_(
    Date.parse(yesterdayKey + 'T00:00:00+09:00') - 2 * 24 * 60 * 60 * 1000,
  );
  const events = fetchPresenceEvents_(sinceKey);
  if (events === null) {
    return;
  }
  recordWorkHoursFromEvents_(events, yesterdayKey);
  recordHomeHoursFromEvents_(events, yesterdayKey);
}

// One-off backfill from a date key (e.g. '2026-11-22') up to
// yesterday, fetching the whole range in a single request.
// One-off backfill of home hours from a date key up to yesterday.
function backfillHomeHours(fromKey) {
  const fetchFrom = jstDateKey_(
    Date.parse(fromKey + 'T00:00:00+09:00') - 2 * 24 * 60 * 60 * 1000,
  );
  const events = fetchPresenceEvents_(fetchFrom);
  if (events === null) {
    return;
  }
  const yesterdayMs = Date.parse(jstDateKey_(Date.now() - 24 * 60 * 60 * 1000) + 'T00:00:00+09:00');
  for (let ms = Date.parse(fromKey + 'T00:00:00+09:00'); ms <= yesterdayMs; ms += 24 * 60 * 60 * 1000) {
    recordHomeHoursFromEvents_(events, jstDateKey_(ms));
  }
}

function backfillWorkHours(fromKey) {
  const events = fetchPresenceEvents_(fromKey);
  if (events === null) {
    return;
  }
  const yesterdayMs = Date.parse(jstDateKey_(Date.now() - 24 * 60 * 60 * 1000) + 'T00:00:00+09:00');
  for (let ms = Date.parse(fromKey + 'T00:00:00+09:00'); ms <= yesterdayMs; ms += 24 * 60 * 60 * 1000) {
    recordWorkHoursFromEvents_(events, jstDateKey_(ms));
  }
}

// Run once from the editor to install the daily ~05:30 JST trigger.
function setupWorkHoursTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'recordYesterdayWorkHours')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('recordYesterdayWorkHours')
    .timeBased()
    .everyDays(1)
    .atHour(5)
    .nearMinute(30)
    .create();
}

// --- Sheet numeric normalization -------------------------------------
// Cells written by outside tools as text (a RAW string write) come
// back from getValues() as strings, and `+` on a string concatenates
// instead of adding (the 2026-11-23 weekly RSS outage). A daily sweep
// rewrites numeric-looking strings in known numeric columns as real
// numbers. Sheets and columns that legitimately hold text are not
// listed here and are never touched — most importantly lab_results,
// whose value column mixes numbers with text results.
const NORMALIZE_NUMERIC_COLUMNS_ = {
  body_composition: [
    'weight_kg', 'bmi', 'body_fat_percent', 'fat_mass_kg', 'muscle_mass_kg',
    'lean_mass_kg', 'body_water_kg', 'protein_mass_kg', 'estimated_bone_mass_kg',
    'basal_metabolic_rate_kcal', 'visceral_fat_level', 'smi', 'leg_muscle_score',
    'height_cm', 'registered_height_cm', 'waist_cm', 'clothing_weight_kg',
    'athlete_index', 'appendicular_skeletal_muscle_mass_kg', 'asm_bw_ratio',
    'mm_h2', 'mm_bw_ratio', 'heart_rate_bpm', 'vascular_age_years',
    'pulse_wave_velocity_m_s', 'nerve_health_score', 'bone_mass_kg',
  ],
  body_segments: ['muscle_mass_kg', 'fat_percent', 'fat_mass_kg'],
  daily_nutrition: [
    'intake_kcal', 'expenditure_kcal', 'balance_kcal', 'protein_g', 'fat_g',
    'carbohydrates_g', 'salt_g', 'calcium_mg', 'iron_mg', 'vitamin_c_mg',
  ],
  steps: ['steps', 'distance_walking_running_m', 'flights_climbed'],
  chat_activity: [
    'user_message_count', 'engaged_minutes_est', 'session_count',
    'late_night_message_count',
  ],
  chat_activity_hours: ['hour', 'user_message_count', 'engaged_minutes_est'],
  chat_activity_daily_hours: ['hour', 'user_message_count', 'engaged_minutes_est'],
  sleep_estimates: ['duration_minutes_est'],
  cpap_reports: [
    'days_in_period', 'usage_days', 'days_over_4h', 'unused_days',
    'total_usage_min', 'avg_usage_min', 'avg_usage_all_days_min',
    'max_usage_min', 'ahi', 'ai', 'hi', 'oai', 'cai', 'longest_apnea_sec',
    'snore_index', 'fl_index', 'rera_index', 'csr_min_per_day',
    'leak_median_l_min', 'leak_95th_l_min', 'pressure_median_cmh2o',
    'pressure_95th_cmh2o', 'pressure_max_cmh2o',
  ],
  work_hours: ['net_work_minutes', 'pair_count'],
  home_segments: ['start_minute', 'end_minute', 'minutes'],
  work_segments: ['start_minute', 'end_minute', 'minutes'],
};

// Pure cell rule: a string that is exactly a numeric literal becomes
// a number; anything else ('', '陰性', '1,234', dates, times) is not
// a candidate. Returns null when the value needs no rewrite.
export const normalizedNumberValue_ = value => {
  if (typeof value !== 'string') {
    return null;
  }
  const text = value.trim();
  if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(text)) {
    return null;
  }
  const num = Number(text);
  return Number.isFinite(num) ? num : null;
};

// Pure sweep over a values grid (header row first). Returns the
// rewrites as {row, col, value} with 0-based grid indexes.
export const collectNumericFixes_ = (values, numericColumns) => {
  if (!Array.isArray(values) || values.length < 2) {
    return [];
  }
  const header = values[0];
  const colIndexes = numericColumns
    .map(name => header.indexOf(name))
    .filter(index => index >= 0);
  const fixes = [];
  for (let r = 1; r < values.length; r += 1) {
    colIndexes.forEach(c => {
      const num = normalizedNumberValue_(values[r][c]);
      if (num !== null) {
        fixes.push({ row: r, col: c, value: num });
      }
    });
  }
  return fixes;
};

// Pure sweep over a daily_nutrition values grid (header row first):
// rows dated before today (JST) whose completeness cell is blank
// become '完了', so a forgotten flag cannot drop a finished day out
// of the completed-only aggregates. Today's row and rows explicitly
// marked (e.g. '途中（当日分）') are never touched.
export const collectCompletenessFixes_ = (values, todayKey) => {
  if (!Array.isArray(values) || values.length < 2) {
    return [];
  }
  const header = values[0];
  const dateCol = header.indexOf('date');
  const completenessCol = header.indexOf('completeness');
  if (dateCol < 0 || completenessCol < 0) {
    return [];
  }
  const fixes = [];
  for (let r = 1; r < values.length; r += 1) {
    const cell = values[r][dateCol];
    const dateKey = cell instanceof Date
      ? jstDateKey_(cell.getTime())
      : String(cell || '').slice(0, 10);
    const completeness = values[r][completenessCol];
    const blank = completeness === '' || completeness === null
      || completeness === undefined
      || (typeof completeness === 'string' && completeness.trim() === '');
    if (blank && /^\d{4}-\d{2}-\d{2}$/.test(dateKey) && dateKey < todayKey) {
      fixes.push({ row: r, col: completenessCol, value: '完了' });
    }
  }
  return fixes;
};

// Trigger entry point: rewrites text-stored numbers across the data
// sheets, and fills blank daily_nutrition completeness flags for
// past days. Idempotent; a second run on clean data changes nothing.
function normalizeSheetNumbers() {
  let total = 0;
  Object.keys(NORMALIZE_NUMERIC_COLUMNS_).forEach(name => {
    const sheet = getSheet(name);
    if (!sheet) {
      return;
    }
    const values = sheet.getDataRange().getValues();
    collectNumericFixes_(values, NORMALIZE_NUMERIC_COLUMNS_[name]).forEach(fix => {
      sheet.getRange(fix.row + 1, fix.col + 1).setValue(fix.value);
      total += 1;
    });
    if (name === 'daily_nutrition') {
      collectCompletenessFixes_(values, jstDateKey_(Date.now())).forEach(fix => {
        sheet.getRange(fix.row + 1, fix.col + 1).setValue(fix.value);
        total += 1;
      });
    }
  });
  return total;
}

// Run once from the editor to install the daily ~04:00 JST trigger.
function setupNormalizeTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'normalizeSheetNumbers')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('normalizeSheetNumbers')
    .timeBased()
    .everyDays(1)
    .atHour(4)
    .nearMinute(0)
    .create();
}
