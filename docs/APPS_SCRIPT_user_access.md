# Per-user report access — Apps Script changes

> **A complete backend is now available at [`apps-script/Code.gs`](../apps-script/Code.gs),
> with install steps in [`apps-script/README.md`](../apps-script/README.md).**
> Use that if you are replacing the script wholesale. This document remains the
> reference for patching an existing `Code.gs` change by change.

The dashboard now reads a per-user `sections` value to decide which reports a user may
open. This document lists the matching backend changes.

Until these are applied, the frontend treats a missing `sections` field as `*` (all
reports), so **nothing breaks** — but limiting a user has no effect either.

## 1. Users sheet — add one column

Add a column named `Sections` to the users tab (`DashUsers`). Values:

| Value | Meaning |
|---|---|
| `*` or empty | All reports the game's `Config` tab enables (default) |
| `retention` | Only the Retention report |
| `retention,ftue,stability` | Only those three |

Existing rows can stay empty — they keep full access.

Section ids are the same ones the `Config` tab uses: `overview`, `growth`, `retention`,
`playtime`, `ftue`, `mechanics`, `economy`, `events`, `liveops`, `stability`, `rating`,
`feedback`, `thresholds`. The `users` (User Management) section is admin-only and is not
assignable.

## 2. `login` — return the value

The frontend reads `resp.user.sections` and stores it in the session.

```js
// inside the login handler, when building the user object to return
return json({
  token: token,
  user: {
    email:    row.email,
    name:     row.name,
    role:     row.role,
    games:    row.games || '*',
    sections: String(row.sections || '*').trim() || '*',   // ← add this
  }
});
```

## 3. `listUsers` — return it per row

The User Management table reads `u.sections` to show the Reports chip.

```js
users.push({
  email:    row[COL.email],
  name:     row[COL.name],
  role:     row[COL.role],
  games:    row[COL.games] || '*',
  sections: String(row[COL.sections] || '*').trim() || '*',  // ← add this
  active:   row[COL.active] === true || String(row[COL.active]).toUpperCase() === 'TRUE',
});
```

## 4. `addUser` — accept it

The Add-user form now sends `&sections=`.

```js
const sections = sanitizeSections(e.parameter.sections);
// append to the row in the same column order as the sheet header
sheet.appendRow([email, name, pwdHash, role, games, active, sections]);
```

## 5. `updateSections` — new action

The Reports chip in User Management calls
`?action=updateSections&token=…&email=…&sections=…`.

```js
case 'updateSections': {
  requireAdmin(token);                                  // admin-only, same as updateRole
  const email    = String(e.parameter.email || '').trim().toLowerCase();
  const sections = sanitizeSections(e.parameter.sections);
  const rowIdx   = findUserRow(email);                  // same helper updateRole uses
  if(rowIdx < 0) return json({ error:'User not found' });
  usersSheet().getRange(rowIdx, COL.sections + 1).setValue(sections);
  invalidateUserCache(email);                           // if login results are cached
  return json({ ok:true, sections:sections });
}
```

Validation helper — keeps junk out of the sheet:

```js
const ASSIGNABLE_SECTIONS = ['overview','growth','retention','playtime','ftue','mechanics',
  'economy','events','liveops','stability','rating','feedback','thresholds'];

function sanitizeSections(raw){
  const v = String(raw == null ? '*' : raw).trim();
  if(v === '' || v === '*') return '*';
  const list = v.split(',')
    .map(function(x){ return x.trim().toLowerCase(); })
    .filter(function(x){ return ASSIGNABLE_SECTIONS.indexOf(x) !== -1; });
  return list.length ? list.join(',') : '*';
}
```

## 6. Enforce it on the data endpoint too — important

The frontend gate is **presentation only**. The main data call
(`?game=…`) still returns the full payload, so a restricted user could read any report's
data straight from the API. For the restriction to be real, filter the response
server-side as well:

```js
// in the main game-data handler, after resolving the caller from the token
const allowed = sanitizeSections(userRow.sections);
if(allowed !== '*'){
  const set = allowed.split(',');
  const KEYS = {                 // section id → response keys it feeds
    retention:['retention'], playtime:['daily'], ftue:['ftue'],
    economy:['economy'], events:['events','shopLevels','dayCounts'],
    liveops:['liveops'], rating:['rating'], feedback:['feedback'],
    growth:['daily'], overview:['daily','retention','ftue','rating'],
    mechanics:['daily'], stability:['daily'], thresholds:['thresholds'],
  };
  const keep = {};
  set.forEach(function(id){ (KEYS[id] || []).forEach(function(k){ keep[k] = true; }); });
  ['daily','retention','ftue','engagement','liveops','economy','events',
   'shopLevels','dayCounts','feedback','rating','thresholds'].forEach(function(k){
    if(!keep[k]) payload[k] = Array.isArray(payload[k]) ? [] : null;
  });
}
// `sections` (the Config tab) must always be returned — the dashboard needs it to build the nav
```

Note that several sections share the `daily` tab, so granting any one of Growth, Playtime,
Mechanics or Stability exposes the whole `daily` row set. Splitting `daily` per section
would need column-level filtering; worth doing only if that matters for your team.

## 7. Also worth fixing: the API key is public

`SHEET_API_URL` and `SHEET_API_KEY` sit in `index.html` in plain text, so anyone who can
load the page can call the API directly with that key. The `token` from `login` is the only
real credential. Consider rejecting data requests that carry no valid `token`, and treating
`key` as nothing more than a cheap filter against random traffic.
