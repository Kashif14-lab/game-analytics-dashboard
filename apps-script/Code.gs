/**
 * Game Analytics Dashboard — Apps Script backend
 * =============================================================================
 * Serves every endpoint index.html calls:
 *
 *   ?action=login          email, pwd(sha256 hex)        -> { token, user }
 *   ?action=listGames      token                         -> { games:[{id,name}] }
 *   ?game=<id>             token, platform?, refresh?    -> full dashboard payload
 *   ?action=listUsers      token (admin)                 -> { users:[...] }
 *   ?action=addUser        token (admin), email, name, pwd, role, games, sections
 *   ?action=updateRole     token (admin), email, role
 *   ?action=updateSections token (admin), email, sections
 *   ?action=removeUser     token (admin), email
 *
 * Design notes
 * -----------------------------------------------------------------------------
 * - Sheet layout is declared in SOURCES below, never hardcoded in the readers.
 *   Each logical dataset lists CANDIDATE tabs; the first tab that exists and has
 *   rows wins. That is what lets the same script read either the new supermarket
 *   tabs (Executive_KPIs, Tutorial FTUE) or the older ones (Daily Metrics,
 *   FTUE Funnel) without a code change.
 * - Headers are matched case-insensitively and whitespace-trimmed, so the live
 *   sheet's " Date" column (leading space) resolves correctly.
 * - Percentages: the sheet stores retention/crash/ANR as fractions (0.2784).
 *   Fields marked type 'pct' are multiplied by 100 so the frontend gets 27.84.
 * - Platform: rows carrying Android/iOS are normalised to 'android'/'ios'.
 *   ?platform=android|ios returns that platform only; 'all' (the default)
 *   aggregates both — counts summed, rates weighted by DAU.
 * - Per-user report access: the Users sheet `Sections` column is returned on
 *   login AND enforced here, so a restricted user cannot read another report's
 *   data by calling the API directly.
 */

// ═════════════════════════════════════════════════════════════════════════════
// CONFIG — edit this block, not the code below
// ═════════════════════════════════════════════════════════════════════════════

var CONFIG = {
  // ─────────────────────────────────────────────────────────────────────────
  // THE WORKBOOK THIS SCRIPT READS
  //
  // Leave '' ONLY if this script is bound to the spreadsheet (i.e. you opened
  // it via the sheet's Extensions > Apps Script). A standalone project has no
  // active spreadsheet and must be given the id explicitly, or every call fails
  // with "Cannot read properties of null".
  //
  // The id is the long string in the workbook URL:
  //   docs.google.com/spreadsheets/d/<THIS PART>/edit
  //
  // Pre-filled with the workbook shared with me — VERIFY it is the one you want
  // before deploying, and replace it if the dashboard reads a different file.
  // ─────────────────────────────────────────────────────────────────────────
  SPREADSHEET_ID: '1AjoANYJak2GawVaiooSGFlaE9nqw-oqm-IMJWfqztZE',

  // Must match SHEET_API_KEY in index.html. This is a cheap filter against random
  // traffic only — it is visible in the page source. The login token is the real
  // credential, which is why REQUIRE_TOKEN_FOR_DATA defaults to true.
  API_KEY: 'X9aPq7LmT4zWv2Rb',

  SESSION_HOURS: 8,      // must match SESSION_HOURS in index.html
  CACHE_MINUTES: 10,     // server-side cache for the data payload
  DEFAULT_PLATFORM: 'all',

  // true  = data calls need a valid login token (recommended)
  // false = the API key alone is enough (legacy behaviour)
  REQUIRE_TOKEN_FOR_DATA: true,

  // Enforce the per-user Sections grant on the data payload, not just in the UI
  ENFORCE_SECTION_ACCESS: true
};

/**
 * Games served by this deployment.
 * spreadsheetId '' falls back to CONFIG.SPREADSHEET_ID, then to the bound
 * spreadsheet. Give a game its own id only when it lives in a different file.
 */
var GAMES = [
  { id: 'smkt', name: 'My Supermarket Simulator 3D', spreadsheetId: '' }
];

/**
 * Where each dataset comes from.
 *
 * Every entry is a list of candidates, tried in order. A candidate is used when
 * its tab exists and has at least one data row. `map` is outputField -> column
 * spec: { from: [accepted header names], type: 'num'|'pct'|'date'|'text' }.
 */
var SOURCES = {

  // ── Daily metrics ──────────────────────────────────────────────────────────
  daily: [
    { tab: 'Executive_KPIs', map: {
        date:        { from: ['Date'],                      type: 'date' },
        platform:    { from: ['Game_Name', 'Platform'],     type: 'platform' },
        installs:    { from: ['New_Installs', 'Installs'],  type: 'num' },
        newUsers:    { from: ['Cohort_Installs_D0', 'New Users', 'NewUsers'], type: 'num' },
        dau:         { from: ['DAU'],                       type: 'num' },
        sessionCount:{ from: ['Sessions_Per_User', 'SessionCount_d0'], type: 'num' },
        sessionLen:  { from: ['Session_Length_D0', 'SessionLength_d0'], type: 'num' },
        playtimeAvg: { from: ['Avg_Playtime_General', 'Playtime avg'],  type: 'num' },
        d0Playtime:  { from: ['Cohort_Playtime_D0', 'D0 Playtime'],     type: 'num' },
        ftue:        { from: ['FTUE Completion % 10 min', 'FTUE'],      type: 'pct' },
        revenue:     { from: ['Revenue', 'Total Revenue'],  type: 'num' }
      } },
    { tab: 'Daily Metrics', map: {
        date:        { from: ['Date'],                      type: 'date' },
        installs:    { from: ['Installs'],                  type: 'num' },
        newUsers:    { from: ['New Users'],                 type: 'num' },
        dau:         { from: ['DAU'],                       type: 'num' },
        sessionCount:{ from: ['SessionCount_d0'],           type: 'num' },
        sessionLen:  { from: ['SessionLength_d0'],          type: 'num' },
        playtimeAvg: { from: ['Playtime avg'],              type: 'num' },
        d0Playtime:  { from: ['D0 Playtime'],               type: 'num' },
        ftue:        { from: ['FTUE Completion % 10 min'],  type: 'pct' },
        crash:       { from: ['Crashes / Critical Bugs'],   type: 'pct' },
        anr:         { from: ['ANR%'],                      type: 'pct' }
      } }
  ],

  // ── Retention cohorts ──────────────────────────────────────────────────────
  retention: [
    { tab: 'Executive_KPIs', map: {
        date:     { from: ['Date'],                  type: 'date' },
        platform: { from: ['Game_Name', 'Platform'], type: 'platform' },
        // Carried so cross-platform blending can weight by cohort size
        newUsers: { from: ['Cohort_Installs_D0'],    type: 'num' },
        d1:       { from: ['D1_Retention'],          type: 'pct' },
        d7:       { from: ['D7_Retention'],          type: 'pct' },
        d14:      { from: ['D14_Retention'],         type: 'pct' }
      } },
    { tab: 'Retention', map: {
        date: { from: ['Date'], type: 'date' },
        d1:   { from: ['D1'],   type: 'pct' },
        d2:   { from: ['D2'],   type: 'pct' },
        d3:   { from: ['D3'],   type: 'pct' },
        d4:   { from: ['D4'],   type: 'pct' },
        d5:   { from: ['D5'],   type: 'pct' },
        d6:   { from: ['D6'],   type: 'pct' },
        d7:   { from: ['D7'],   type: 'pct' }
      } }
  ],

  // ── FTUE funnel (one row per date x step) ──────────────────────────────────
  ftue: [
    { tab: 'Tutorial FTUE', map: {
        date:           { from: ['Date'],            type: 'date' },
        platform:       { from: ['Game_Name'],       type: 'platform' },
        id:             { from: ['Step_ID'],         type: 'num' },
        name:           { from: ['Step_Name'],       type: 'text' },
        users:          { from: ['User_Amount'],     type: 'num' },
        avgPlaytimeSec: { from: ['Playtime_Median'], type: 'num' },
        newUsers:       { from: ['Total_Active'],    type: 'num' }
      } },
    { tab: 'FTUE Funnel', map: {
        date:           { from: ['Date'],             type: 'date' },
        id:             { from: ['Step Id'],          type: 'num' },
        name:           { from: ['Step Name'],        type: 'text' },
        users:          { from: ['Users'],            type: 'num' },
        avgPlaytimeSec: { from: ['Playtime_median'],  type: 'num' },
        newUsers:       { from: ['NewUsers'],         type: 'num' }
      } }
  ],

  // ── Shop level / day count progression (one tab, split by Metric_Type) ─────
  progression: [
    { tab: 'ShopLevel DayCount', map: {
        platform:       { from: ['Platform'],         type: 'platform' },
        metric:         { from: ['Metric_Type'],      type: 'text' },
        value:          { from: ['Level_or_Day'],     type: 'num' },
        avgPlaytimeSec: { from: ['Playtime_Median'],  type: 'num' },
        users:          { from: ['Users', 'Count'],   type: 'num' }
      } }
  ],

  // ── Android / iOS stability, merged into `daily` by date ───────────────────
  stabilityAndroid: [
    { tab: 'Stability_And', map: {
        date:  { from: ['Date'],       type: 'date' },
        anr:   { from: ['ANR Rate'],   type: 'pct' },
        crash: { from: ['Crash Rate'], type: 'pct' }
      } }
  ],
  stabilityIos: [
    { tab: 'IOS_Stability', map: {
        date:  { from: ['Date'],             type: 'date' },
        crash: { from: ['Crashes', 'Crash Rate'], type: 'pct' }
      } }
  ],

  // ── In-game NPS / rating survey ────────────────────────────────────────────
  rating: [
    { tab: 'Ratings', map: {
        date:         { from: ['Date'],         type: 'date' },
        platform:     { from: ['Platform'],     type: 'platform' },
        nps:          { from: ['NPS'],          type: 'num' },
        promoters:    { from: ['Promoters'],    type: 'num' },
        passives:     { from: ['Passives'],     type: 'num' },
        detractors:   { from: ['Detractors'],   type: 'num' },
        inGameRating: { from: ['InGameRating'], type: 'num' },
        responses:    { from: ['Responses'],    type: 'num' }
      } }
  ],

  // ── Team feedback ──────────────────────────────────────────────────────────
  feedback: [
    { tab: 'Team Feedback', map: {
        date:     { from: ['Date'],                     type: 'date' },
        author:   { from: ['Reported By', 'Author'],    type: 'text' },
        category: { from: ['Category'],                 type: 'text' },
        text:     { from: ['Description', 'Text'],      type: 'text' },
        status:   { from: ['Status'],                   type: 'text' }
      } }
  ],

  // ── Optional tabs: absent means the section simply renders empty ───────────
  economy: [
    { tab: 'Economy', map: {
        date:         { from: ['Date'],         type: 'date' },
        platform:     { from: ['Platform'],     type: 'platform' },
        category:     { from: ['Category'],     type: 'text' },
        currency:     { from: ['Currency'],     type: 'text' },
        flow:         { from: ['Flow'],         type: 'text' },
        amount:       { from: ['Amount'],       type: 'num' },
        transactions: { from: ['Transactions'], type: 'num' },
        shopLevel:    { from: ['ShopLevel', 'Shop Level'], type: 'num' }
      } }
  ],
  events: [
    { tab: 'Events', map: {
        date:      { from: ['Date'],       type: 'date' },
        platform:  { from: ['Platform'],   type: 'platform' },
        eventName: { from: ['EventName', 'Event Name'], type: 'text' },
        users:     { from: ['Users'],      type: 'num' },
        avgValue:  { from: ['AvgValue', 'Avg Value'],   type: 'num' },
        unitLabel: { from: ['UnitLabel', 'Unit Label'], type: 'text' }
      } }
  ],
  liveops: [
    { tab: 'LiveOps', map: {
        id:           { from: ['Id', 'ID'],        type: 'text' },
        platform:     { from: ['Platform'],        type: 'platform' },
        name:         { from: ['Name'],            type: 'text' },
        type:         { from: ['Type'],            type: 'text' },
        status:       { from: ['Status'],          type: 'text' },
        startDate:    { from: ['StartDate', 'Start Date'], type: 'date' },
        endDate:      { from: ['EndDate', 'End Date'],     type: 'date' },
        uplift:       { from: ['Uplift'],          type: 'num' },
        upliftMetric: { from: ['UpliftMetric', 'Uplift Metric'], type: 'text' }
      } }
  ],
  thresholds: [
    { tab: 'Thresholds', map: {
        key: { from: ['Key'],         type: 'text' },
        val: { from: ['Val', 'Value'], type: 'num' }
      } }
  ],
  sections: [
    { tab: 'Config', map: {
        section: { from: ['Section'], type: 'text' },
        enabled: { from: ['Enabled'], type: 'text' },
        label:   { from: ['Label'],   type: 'text' },
        order:   { from: ['Order'],   type: 'num' }
      } }
  ]
};

/** Users tab — the only sheet whose column names are fixed by this script. */
var USERS_TAB = 'DashUsers';
var USER_COLS = {
  email:    ['Email'],
  name:     ['Name'],
  pwd:      ['Password', 'Pwd'],
  role:     ['Role'],
  games:    ['Games'],
  active:   ['Active'],
  sections: ['Sections', 'Reports']
};

/** Reports an admin may assign. Must match SECTION_META in index.html. */
var ASSIGNABLE_SECTIONS = ['overview', 'growth', 'retention', 'playtime', 'ftue',
  'mechanics', 'economy', 'events', 'liveops', 'stability', 'rating', 'feedback',
  'thresholds'];

/** Which payload keys each report needs. Used to filter data per user. */
var SECTION_DATA_KEYS = {
  overview:   ['daily', 'retention', 'ftue', 'rating'],
  growth:     ['daily'],
  retention:  ['retention'],
  playtime:   ['daily'],
  ftue:       ['ftue'],
  mechanics:  ['daily'],
  economy:    ['economy'],
  events:     ['events', 'shopLevels', 'dayCounts'],
  liveops:    ['liveops'],
  stability:  ['daily'],
  rating:     ['rating'],
  feedback:   ['feedback'],
  thresholds: ['thresholds']
};

// ═════════════════════════════════════════════════════════════════════════════
// ENTRY POINT
// ═════════════════════════════════════════════════════════════════════════════

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (String(p.key || '') !== CONFIG.API_KEY) return json({ error: 'Invalid API key' });

    switch (String(p.action || '')) {
      case 'login':          return json(handleLogin(p));
      case 'listGames':      return json(handleListGames(p));
      case 'listUsers':      return json(handleListUsers(p));
      case 'addUser':        return json(handleAddUser(p));
      case 'updateRole':     return json(handleUpdateRole(p));
      case 'updateSections': return json(handleUpdateSections(p));
      case 'removeUser':     return json(handleRemoveUser(p));
      case '':               return json(handleData(p));
      default:               return json({ error: 'Unknown action: ' + p.action });
    }
  } catch (err) {
    return json({ error: String(err && err.message ? err.message : err) });
  }
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ═════════════════════════════════════════════════════════════════════════════
// AUTH
// ═════════════════════════════════════════════════════════════════════════════

function handleLogin(p) {
  var email = normEmail(p.email);
  var pwd   = String(p.pwd || '');
  if (!email || !pwd) return { error: 'Email and password required' };

  var user = findUser(email);
  if (!user) return { error: 'Invalid email or password' };
  if (!user.active) return { error: 'Account disabled' };
  if (!timingSafeEquals(String(user.pwd || '').toLowerCase(), pwd.toLowerCase())) {
    return { error: 'Invalid email or password' };
  }

  var token = issueToken(email);
  return { token: token, user: publicUser(user) };
}

/** The user object the frontend stores in its session. Never includes the hash. */
function publicUser(u) {
  return {
    email:    u.email,
    name:     u.name,
    role:     u.role,
    games:    u.games || '*',
    sections: sanitizeSections(u.sections)
  };
}

function issueToken(email) {
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().slice(0, 8);
  var store = readSessions();
  store[token] = { email: email, expires: Date.now() + CONFIG.SESSION_HOURS * 3600 * 1000 };
  writeSessions(pruneSessions(store));
  return token;
}

function readSessions() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('sessions') || '{}'); }
  catch (e) { return {}; }
}

function writeSessions(store) {
  PropertiesService.getScriptProperties().setProperty('sessions', JSON.stringify(store));
}

function pruneSessions(store) {
  var now = Date.now(), out = {};
  Object.keys(store).forEach(function (t) {
    if (store[t] && store[t].expires > now) out[t] = store[t];
  });
  return out;
}

/** Resolves a token to a live user row, or null. */
function userFromToken(token) {
  token = String(token || '');
  if (!token) return null;
  var s = readSessions()[token];
  if (!s || s.expires <= Date.now()) return null;
  var u = findUser(s.email);
  return (u && u.active) ? u : null;
}

function requireUser(p) {
  var u = userFromToken(p.token);
  if (!u) throw new Error('unauthorized');
  return u;
}

function requireAdmin(p) {
  var u = requireUser(p);
  if (String(u.role || '').toLowerCase() !== 'admin') throw new Error('unauthorized: admin only');
  return u;
}

/** Compares two equal-purpose strings without an early exit on first mismatch. */
function timingSafeEquals(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

// ═════════════════════════════════════════════════════════════════════════════
// USER MANAGEMENT
// ═════════════════════════════════════════════════════════════════════════════

function usersSheet() {
  var sh = book('').getSheetByName(USERS_TAB);
  if (!sh) throw new Error('Users tab "' + USERS_TAB + '" not found');
  return sh;
}

/** Reads the users tab into objects plus the header index, for in-place writes. */
function readUsers() {
  var sh = usersSheet();
  var values = sh.getDataRange().getValues();
  if (!values.length) return { rows: [], col: {}, sheet: sh };

  var headers = values[0].map(normHeader);
  var col = {};
  Object.keys(USER_COLS).forEach(function (field) {
    col[field] = headerIndex(headers, USER_COLS[field]);
  });

  var rows = [];
  for (var r = 1; r < values.length; r++) {
    var v = values[r];
    var email = col.email >= 0 ? normEmail(v[col.email]) : '';
    if (!email) continue;
    rows.push({
      rowIndex: r + 1,                                  // 1-based sheet row
      email:    email,
      name:     col.name     >= 0 ? String(v[col.name] || '') : '',
      pwd:      col.pwd      >= 0 ? String(v[col.pwd]  || '') : '',
      role:     col.role     >= 0 ? String(v[col.role] || 'viewer').toLowerCase() : 'viewer',
      games:    col.games    >= 0 ? String(v[col.games] || '*') : '*',
      sections: col.sections >= 0 ? String(v[col.sections] || '*') : '*',
      active:   col.active   >= 0 ? isTrue(v[col.active]) : true
    });
  }
  return { rows: rows, col: col, sheet: sh };
}

function findUser(email) {
  email = normEmail(email);
  var all = readUsers().rows;
  for (var i = 0; i < all.length; i++) if (all[i].email === email) return all[i];
  return null;
}

function handleListUsers(p) {
  requireAdmin(p);
  return { users: readUsers().rows.map(function (u) {
    return {
      email:    u.email,
      name:     u.name,
      role:     u.role,
      games:    u.games || '*',
      sections: sanitizeSections(u.sections),
      active:   u.active
    };
  }) };
}

function handleAddUser(p) {
  requireAdmin(p);
  var email = normEmail(p.email);
  var pwd   = String(p.pwd || '');
  if (!email || !pwd) return { error: 'Email and password required' };
  if (findUser(email)) return { error: 'User already exists' };

  var u = readUsers();
  var width = Math.max.apply(null, Object.keys(u.col).map(function (k) { return u.col[k]; }).concat([0])) + 1;
  var row = new Array(width).fill('');
  function put(field, value) { if (u.col[field] >= 0) row[u.col[field]] = value; }

  put('email', email);
  put('name', String(p.name || ''));
  put('pwd', pwd.toLowerCase());                        // already SHA-256 from the client
  put('role', sanitizeRole(p.role));
  put('games', String(p.games || '*').trim() || '*');
  put('sections', sanitizeSections(p.sections));
  put('active', true);

  u.sheet.appendRow(row);
  return { ok: true, email: email };
}

function handleUpdateRole(p) {
  var admin = requireAdmin(p);
  var email = normEmail(p.email);
  var role  = sanitizeRole(p.role);
  var u = readUsers();
  var target = firstMatch(u.rows, email);
  if (!target) return { error: 'User not found' };
  if (target.email === admin.email && role !== 'admin') {
    return { error: 'You cannot remove your own admin role' };
  }
  if (u.col.role < 0) return { error: 'Users tab has no Role column' };
  u.sheet.getRange(target.rowIndex, u.col.role + 1).setValue(role);
  return { ok: true, role: role };
}

function handleUpdateSections(p) {
  requireAdmin(p);
  var email    = normEmail(p.email);
  var sections = sanitizeSections(p.sections);
  var u = readUsers();
  var target = firstMatch(u.rows, email);
  if (!target) return { error: 'User not found' };
  if (u.col.sections < 0) {
    return { error: 'Users tab has no Sections column — add a column named "Sections"' };
  }
  u.sheet.getRange(target.rowIndex, u.col.sections + 1).setValue(sections);
  return { ok: true, sections: sections };
}

function handleRemoveUser(p) {
  var admin = requireAdmin(p);
  var email = normEmail(p.email);
  if (email === admin.email) return { error: 'You cannot remove yourself' };
  var u = readUsers();
  var target = firstMatch(u.rows, email);
  if (!target) return { error: 'User not found' };
  u.sheet.deleteRow(target.rowIndex);
  return { ok: true };
}

function firstMatch(rows, email) {
  for (var i = 0; i < rows.length; i++) if (rows[i].email === email) return rows[i];
  return null;
}

function sanitizeRole(raw) {
  var r = String(raw || 'viewer').trim().toLowerCase();
  return (r === 'admin' || r === 'manager' || r === 'viewer') ? r : 'viewer';
}

/** '*' for everything, else a CSV of known section ids. Unknown ids are dropped. */
function sanitizeSections(raw) {
  var v = String(raw == null ? '*' : raw).trim();
  if (v === '' || v === '*') return '*';
  var out = v.split(',')
    .map(function (x) { return x.trim().toLowerCase(); })
    .filter(function (x) { return ASSIGNABLE_SECTIONS.indexOf(x) !== -1; });
  // De-duplicate while keeping order
  var seen = {}, uniq = [];
  out.forEach(function (x) { if (!seen[x]) { seen[x] = true; uniq.push(x); } });
  return uniq.length ? uniq.join(',') : '*';
}

// ═════════════════════════════════════════════════════════════════════════════
// GAMES
// ═════════════════════════════════════════════════════════════════════════════

function handleListGames(p) {
  var user = userFromToken(p.token);
  if (!user) return { games: [] };
  return { games: GAMES
    .filter(function (g) { return userCanSeeGame(user, g.id); })
    .map(function (g) { return { id: g.id, name: g.name }; }) };
}

function userCanSeeGame(user, gameId) {
  var allowed = String(user.games || '*').trim();
  if (allowed === '' || allowed === '*') return true;
  return allowed.split(',').map(function (x) { return x.trim().toLowerCase(); })
    .indexOf(String(gameId).toLowerCase()) !== -1;
}

function gameById(id) {
  for (var i = 0; i < GAMES.length; i++) if (GAMES[i].id === id) return GAMES[i];
  return null;
}

// ═════════════════════════════════════════════════════════════════════════════
// DASHBOARD DATA
// ═════════════════════════════════════════════════════════════════════════════

function handleData(p) {
  var user = null;
  if (CONFIG.REQUIRE_TOKEN_FOR_DATA || p.token) {
    user = userFromToken(p.token);
    if (!user && CONFIG.REQUIRE_TOKEN_FOR_DATA) return { error: 'unauthorized' };
  }

  var gameId = String(p.game || (GAMES[0] && GAMES[0].id) || '');
  var game = gameById(gameId);
  if (!game) return { error: 'Unknown game: ' + gameId };
  if (user && !userCanSeeGame(user, gameId)) return { error: 'unauthorized: no access to this game' };

  var platform = normPlatform(p.platform || CONFIG.DEFAULT_PLATFORM) || 'all';
  var cacheKey = 'data_' + gameId + '_' + platform;
  var cache = CacheService.getScriptCache();
  var payload = null;

  // refresh=1 bypasses the read, but still refreshes the stored copy
  if (String(p.refresh || '') !== '1') {
    var hit = cache.get(cacheKey);
    if (hit) {
      try { payload = JSON.parse(hit); payload._cached = true; } catch (e) { payload = null; }
    }
  }

  if (!payload) {
    payload = buildPayload(game, platform);
    try { cache.put(cacheKey, JSON.stringify(payload), CONFIG.CACHE_MINUTES * 60); } catch (e) {}
    payload._cached = false;
  }

  if (user && CONFIG.ENFORCE_SECTION_ACCESS) payload = filterForUser(payload, user);
  return payload;
}

function buildPayload(game, platform) {
  var sid = game.spreadsheetId || '';

  var daily      = readSource(sid, SOURCES.daily, platform);
  var retention  = readSource(sid, SOURCES.retention, platform);
  var ftue       = readSource(sid, SOURCES.ftue, platform);
  var rating     = readSource(sid, SOURCES.rating, platform);
  var feedback   = readSource(sid, SOURCES.feedback, 'all');
  var economy    = readSource(sid, SOURCES.economy, platform);
  var events     = readSource(sid, SOURCES.events, platform);
  var liveops    = readSource(sid, SOURCES.liveops, 'all');
  var thresholds = readSource(sid, SOURCES.thresholds, 'all');
  var sections   = readSource(sid, SOURCES.sections, 'all');

  daily = mergeStability(sid, daily, platform);

  var prog = splitProgression(readSource(sid, SOURCES.progression, platform));

  return {
    game:       { id: game.id, name: game.name },
    platform:   platform,
    sections:   sections,
    daily:      sortByDate(daily),
    retention:  sortByDate(retention),
    ftue:       ftue,
    engagement: [],                       // not used by the dashboard
    liveops:    liveops,
    economy:    economy,
    events:     events,
    shopLevels: prog.shopLevels,
    dayCounts:  prog.dayCounts,
    feedback:   sortByDate(feedback),
    rating:     sortByDate(rating),
    thresholds: thresholds,
    lastSync:   new Date().toISOString()
  };
}

/**
 * Blanks out the datasets a restricted user has no report for. `sections` is
 * always returned — the dashboard needs it to build the nav.
 */
function filterForUser(payload, user) {
  var allowed = sanitizeSections(user.sections);
  if (allowed === '*' || String(user.role).toLowerCase() === 'admin') return payload;

  var keep = {};
  allowed.split(',').forEach(function (id) {
    (SECTION_DATA_KEYS[id] || []).forEach(function (k) { keep[k] = true; });
  });

  ['daily', 'retention', 'ftue', 'engagement', 'liveops', 'economy', 'events',
   'shopLevels', 'dayCounts', 'feedback', 'rating', 'thresholds'].forEach(function (k) {
    if (!keep[k]) payload[k] = [];
  });
  return payload;
}

/** Folds the per-platform stability tabs into the daily rows, matched on date. */
function mergeStability(sid, daily, platform) {
  var byDate = {};

  function absorb(rows, plat) {
    rows.forEach(function (r) {
      if (!r.date) return;
      var k = r.date + '|' + plat;
      byDate[k] = { crash: r.crash, anr: r.anr };
    });
  }
  if (platform === 'android' || platform === 'all') absorb(readSource(sid, SOURCES.stabilityAndroid, 'all'), 'android');
  if (platform === 'ios'     || platform === 'all') absorb(readSource(sid, SOURCES.stabilityIos, 'all'), 'ios');

  return daily.map(function (row) {
    if (row.crash != null && row.anr != null) return row;         // already present
    var plat = row.platform || (platform === 'all' ? 'android' : platform);
    var hit = byDate[row.date + '|' + plat] || byDate[row.date + '|android'];
    if (hit) {
      if (row.crash == null) row.crash = hit.crash;
      if (row.anr   == null) row.anr   = hit.anr;
    }
    if (row.crash != null && row.crashFree == null) row.crashFree = round(100 - row.crash, 2);
    return row;
  });
}

/** One tab holds both progressions; Metric_Type decides which list a row joins. */
function splitProgression(rows) {
  var levels = [], days = [];
  rows.forEach(function (r) {
    var m = String(r.metric || '').toLowerCase();
    if (m.indexOf('level') !== -1) {
      levels.push({ level: r.value, users: r.users, avgPlaytimeSec: r.avgPlaytimeSec });
    } else if (m.indexOf('day') !== -1) {
      days.push({ day: r.value, users: r.users, avgPlaytimeSec: r.avgPlaytimeSec });
    }
  });
  levels.sort(function (a, b) { return a.level - b.level; });
  days.sort(function (a, b) { return a.day - b.day; });
  return { shopLevels: levels, dayCounts: days };
}

// ═════════════════════════════════════════════════════════════════════════════
// SHEET READING
// ═════════════════════════════════════════════════════════════════════════════

/**
 * Resolves the workbook to read: an explicit id, else CONFIG.SPREADSHEET_ID,
 * else the bound spreadsheet. Standalone projects have no bound spreadsheet,
 * so this fails loudly rather than returning null and surfacing later as an
 * unhelpful "Cannot read properties of null" somewhere further down.
 */
function book(spreadsheetId) {
  var id = String(spreadsheetId || CONFIG.SPREADSHEET_ID || '').trim();
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      throw new Error('Cannot open spreadsheet "' + id + '". Check CONFIG.SPREADSHEET_ID ' +
        'is the id from the workbook URL and that this account can open it. (' +
        (e && e.message ? e.message : e) + ')');
    }
  }
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) {
    throw new Error('No spreadsheet available: this script is not bound to one. ' +
      'Set CONFIG.SPREADSHEET_ID at the top of Code.gs to the id in the workbook URL ' +
      '(docs.google.com/spreadsheets/d/<ID>/edit).');
  }
  return active;
}

/**
 * Reads the first candidate tab that exists and has rows, maps its columns to
 * the output field names, then applies the platform filter / aggregation.
 */
function readSource(spreadsheetId, candidates, platform) {
  if (!candidates || !candidates.length) return [];
  var ss = book(spreadsheetId);

  for (var i = 0; i < candidates.length; i++) {
    var def = candidates[i];
    var sh = ss.getSheetByName(def.tab);
    if (!sh) continue;

    var values = sh.getDataRange().getValues();
    if (values.length < 2) continue;

    var headers = values[0].map(normHeader);
    var cols = {};
    Object.keys(def.map).forEach(function (field) {
      cols[field] = headerIndex(headers, def.map[field].from);
    });

    var rows = [];
    for (var r = 1; r < values.length; r++) {
      var raw = values[r];
      if (isBlankRow(raw)) continue;

      var out = {}, hasValue = false;
      Object.keys(def.map).forEach(function (field) {
        var idx = cols[field];
        if (idx < 0) { out[field] = null; return; }
        var v = coerce(raw[idx], def.map[field].type);
        out[field] = v;
        if (v !== null && v !== '') hasValue = true;
      });
      if (hasValue) rows.push(out);
    }
    if (rows.length) return applyPlatform(rows, platform);
  }
  return [];
}

function coerce(value, type) {
  if (value === null || value === undefined || value === '') return null;
  switch (type) {
    case 'date':     return toIsoDate(value);
    case 'num':      return toNum(value);
    case 'pct':      return toPct(value);
    case 'platform': return normPlatform(value);
    default:         return String(value).trim();
  }
}

function toNum(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v).replace(/[%,\s]/g, '');
  var n = parseFloat(s);
  return isNaN(n) ? null : n;
}

/**
 * The live sheet stores percentages as fractions (0.2784 = 27.84%), but some
 * tabs already store whole numbers. Values at or below 1 are read as fractions
 * and scaled; anything above 1 is taken as already being a percentage.
 */
function toPct(v) {
  var n = toNum(v);
  if (n === null) return null;
  var pct = (n !== 0 && Math.abs(n) <= 1) ? n * 100 : n;
  return round(pct, 4);
}

function toIsoDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'UTC', 'yyyy-MM-dd');
  var s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  var d = new Date(s);
  return isNaN(d.getTime()) ? s : Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

/**
 * The workbook names platforms five different ways — "Android: Supermarket",
 * "My Supermarket Simulator 3D (iOS)", "PS_Android_...", bundle ids, and plain
 * "android". They all collapse to 'android' / 'ios' here.
 */
function normPlatform(v) {
  var s = String(v == null ? '' : v).toLowerCase();
  if (!s) return null;
  if (s === 'all' || s === 'both' || s === '*') return 'all';
  if (s.indexOf('ios') !== -1 || s.indexOf('iphone') !== -1 || s.indexOf('apple') !== -1 ||
      s.indexOf('com.playspare.store') !== -1 || s.indexOf('6511238101') !== -1) return 'ios';
  if (s.indexOf('android') !== -1 || s.indexOf('google') !== -1 ||
      s.indexOf('com.playspare.supermarket') !== -1) return 'android';
  return null;
}

/** Header matching: trimmed, case-insensitive, punctuation-insensitive. */
function normHeader(h) {
  return String(h == null ? '' : h).replace(/ /g, ' ').trim().toLowerCase();
}

function headerIndex(headers, aliases) {
  for (var a = 0; a < aliases.length; a++) {
    var want = normHeader(aliases[a]);
    for (var i = 0; i < headers.length; i++) if (headers[i] === want) return i;
  }
  // Second pass: ignore spaces, underscores and punctuation ("Step Id" = "step_id")
  var loose = function (s) { return s.replace(/[^a-z0-9]/g, ''); };
  for (var a2 = 0; a2 < aliases.length; a2++) {
    var w = loose(normHeader(aliases[a2]));
    for (var j = 0; j < headers.length; j++) if (loose(headers[j]) === w) return j;
  }
  return -1;
}

function isBlankRow(arr) {
  for (var i = 0; i < arr.length; i++) {
    if (arr[i] !== '' && arr[i] !== null && arr[i] !== undefined) return false;
  }
  return true;
}

function isTrue(v) {
  if (v === true) return true;
  var s = String(v == null ? '' : v).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1';
}

function normEmail(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

function round(n, places) {
  if (n === null || n === undefined || isNaN(n)) return null;
  var f = Math.pow(10, places || 0);
  return Math.round(n * f) / f;
}

function sortByDate(rows) {
  return rows.slice().sort(function (a, b) {
    return String(a.date || '') < String(b.date || '') ? -1 : 1;
  });
}

// ═════════════════════════════════════════════════════════════════════════════
// PLATFORM FILTER / AGGREGATION
// ═════════════════════════════════════════════════════════════════════════════

/** Fields that add up across platforms. Everything else is averaged. */
var SUM_FIELDS = ['installs', 'newUsers', 'dau', 'users', 'responses', 'amount',
  'transactions', 'revenue', 'promoters', 'passives', 'detractors'];

/**
 * Blending Android and iOS means averaging rates, and a flat average is wrong:
 * iOS is a fraction of Android's audience, so an unweighted mean would let it
 * swing the blended number far beyond its real share.
 *
 * Cohort metrics (retention, D0 playtime, FTUE) are weighted by the size of the
 * cohort they describe; everything else is weighted by DAU. The first field in
 * the list with a positive total across the group wins, so a dataset that does
 * not carry one weight still blends sensibly on the next.
 */
var COHORT_FIELDS = ['d0Playtime', 'sessionLen', 'sessionCount', 'ftue',
  'd1', 'd2', 'd3', 'd4', 'd5', 'd6', 'd7', 'd14'];
var COHORT_WEIGHTS = ['newUsers', 'installs', 'dau'];
var GENERAL_WEIGHTS = ['dau', 'newUsers', 'installs'];

function weightCandidatesFor(field) {
  return COHORT_FIELDS.indexOf(field) !== -1 ? COHORT_WEIGHTS : GENERAL_WEIGHTS;
}

function applyPlatform(rows, platform) {
  if (!rows.length) return rows;
  var tagged = rows.some(function (r) { return r.platform === 'android' || r.platform === 'ios'; });
  if (!tagged) return rows;                      // single-platform tab, nothing to do

  if (platform === 'android' || platform === 'ios') {
    return rows.filter(function (r) { return r.platform === platform; });
  }
  return aggregatePlatforms(rows);
}

/**
 * Combines the Android and iOS rows for the same key into one. Counts are
 * summed; rates and averages are weighted by DAU so a small platform cannot
 * drag the blended number around.
 */
function aggregatePlatforms(rows) {
  var groups = {}, order = [];

  rows.forEach(function (r) {
    var key = [r.date || '', r.id || '', r.name || '', r.eventName || '',
               r.category || '', r.currency || '', r.flow || '',
               r.metric || '', r.value || '', r.key || ''].join('|');
    if (!groups[key]) { groups[key] = []; order.push(key); }
    groups[key].push(r);
  });

  return order.map(function (key) {
    var members = groups[key];
    if (members.length === 1) {
      var only = shallowCopy(members[0]);
      only.platform = 'all';
      return only;
    }

    var out = shallowCopy(members[0]);
    out.platform = 'all';

    // Pre-compute each possible weight vector once for this group
    var weightSets = {};
    COHORT_WEIGHTS.concat(GENERAL_WEIGHTS).forEach(function (w) {
      if (weightSets[w]) return;
      var vec = members.map(function (m) { return toNum(m[w]) || 0; });
      weightSets[w] = { vec: vec, total: vec.reduce(function (s, v) { return s + v; }, 0) };
    });

    Object.keys(out).forEach(function (field) {
      if (field === 'platform') return;
      var vals = members.map(function (m) { return m[field]; });
      if (typeof vals[0] !== 'number') return;

      if (SUM_FIELDS.indexOf(field) !== -1) {
        out[field] = round(vals.reduce(function (s, v) { return s + (toNum(v) || 0); }, 0), 4);
        return;
      }

      var candidates = weightCandidatesFor(field);
      var chosen = null;
      for (var c = 0; c < candidates.length; c++) {
        var set = weightSets[candidates[c]];
        if (set && set.total > 0) { chosen = set; break; }
      }

      if (chosen) {
        var acc = 0;
        members.forEach(function (m, i) { acc += (toNum(m[field]) || 0) * chosen.vec[i]; });
        out[field] = round(acc / chosen.total, 4);
      } else {
        var nums = vals.map(toNum).filter(function (v) { return v !== null; });
        out[field] = nums.length ? round(nums.reduce(function (s, v) { return s + v; }, 0) / nums.length, 4) : null;
      }
    });
    return out;
  });
}

function shallowCopy(o) {
  var out = {};
  Object.keys(o).forEach(function (k) { out[k] = o[k]; });
  return out;
}

// ═════════════════════════════════════════════════════════════════════════════
// SETUP / MAINTENANCE — run these from the Apps Script editor, not the web app
// ═════════════════════════════════════════════════════════════════════════════

/**
 * Adds the Sections column to the users tab if it is missing, and backfills
 * every existing row with '*' so nobody loses access. Safe to run twice.
 */
function setupSectionsColumn() {
  var sh = usersSheet();
  var headers = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  if (headerIndex(headers.map(normHeader), USER_COLS.sections) !== -1) {
    Logger.log('Sections column already present.');
    return;
  }
  var col = sh.getLastColumn() + 1;
  sh.getRange(1, col).setValue('Sections');
  var last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, col, last - 1, 1).setValue('*');
  }
  Logger.log('Added Sections column at ' + col + ' and backfilled ' + (last - 1) + ' rows with "*".');
}

/** Hashes a plaintext password the same way the dashboard does, for seeding. */
function hashPassword(plain) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, plain, Utilities.Charset.UTF_8);
  var hex = bytes.map(function (b) {
    return ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join('');
  Logger.log(hex);
  return hex;
}

/** Signs everyone out. Use after changing SESSION_HOURS or on a suspected leak. */
function clearAllSessions() {
  PropertiesService.getScriptProperties().deleteProperty('sessions');
  Logger.log('All sessions cleared.');
}

/** Drops the cached payloads so the next load reads the sheet. */
function clearDataCache() {
  var keys = [];
  GAMES.forEach(function (g) {
    ['all', 'android', 'ios'].forEach(function (p) { keys.push('data_' + g.id + '_' + p); });
  });
  CacheService.getScriptCache().removeAll(keys);
  Logger.log('Cleared: ' + keys.join(', '));
}

/**
 * Reads every configured source and logs what resolved and what did not.
 * Run this first after deploying — it tells you which tabs and columns the
 * mapping actually found, without having to open the dashboard.
 */
function diagnose() {
  var ss = book(GAMES[0] ? GAMES[0].spreadsheetId : '');
  var present = ss.getSheets().map(function (s) { return s.getName(); });
  Logger.log('Tabs in workbook: ' + present.join(', '));

  Object.keys(SOURCES).forEach(function (name) {
    var used = null;
    SOURCES[name].forEach(function (def) {
      if (used) return;
      var sh = ss.getSheetByName(def.tab);
      if (sh && sh.getLastRow() > 1) used = def;
    });
    if (!used) {
      Logger.log('- ' + name + ': NO SOURCE (tried ' +
        SOURCES[name].map(function (d) { return d.tab; }).join(', ') + ')');
      return;
    }
    var headers = ss.getSheetByName(used.tab)
      .getRange(1, 1, 1, ss.getSheetByName(used.tab).getLastColumn()).getValues()[0].map(normHeader);
    var missing = Object.keys(used.map).filter(function (f) {
      return headerIndex(headers, used.map[f].from) === -1;
    });
    Logger.log('- ' + name + ': "' + used.tab + '"' +
      (missing.length ? ' | columns not found: ' + missing.join(', ') : ' | all columns found'));
  });

  var u = readUsers();
  Logger.log('Users: ' + u.rows.length + ' row(s); Sections column ' +
    (u.col.sections >= 0 ? 'present' : 'MISSING — run setupSectionsColumn()'));
}
