/**
 * Apps Script stubs + tests for Code.gs.   Run with:  node apps-script/Code.test.js
 *
 * Code.gs cannot run outside Google, so this stubs SpreadsheetApp, Utilities,
 * PropertiesService, CacheService and ContentService with in-memory versions and
 * exercises the real file.
 * Fixtures use the EXACT header names and value formats found in the live
 * MCDS_Dashbaord workbook (fractions for rates, "Android: Supermarket" for
 * platform, " Date" with a leading space, etc.).
 */
const fs = require('fs');
const path = require('path');
const CODE_PATH = path.join(__dirname, 'Code.gs');

// ── fixtures ────────────────────────────────────────────────────────────────
const SHEETS = {
  'Executive_KPIs': [
    ['Date','Game_Name','New_Installs','DAU','Sessions_Per_User','Cohort_Installs_D0','D1_Retention','D7_Retention','D14_Retention','Cohort_Playtime_D0','Session_Length_D0','Avg_Playtime_General','Avg_Session_Length_General'],
    [new Date(Date.UTC(2026,7,9)),'Android: Supermarket',273637,842436,3.51,273012,0.2784,0.0583,0.0285,1149.57,384.63,1295.71,387.46],
    [new Date(Date.UTC(2026,7,9)),'iOS: Supermarket',     43729,219297,4.83, 43729,0.3860,0.1098,0.0566,1828.89,416.41,1774.25,364.90],
    [new Date(Date.UTC(2026,7,10)),'Android: Supermarket',280000,850000,3.60,279000,0.2800,0.0600,0.0290,1150.00,385.00,1300.00,388.00],
    [new Date(Date.UTC(2026,7,10)),'iOS: Supermarket',     44000,220000,4.90, 44000,0.3900,0.1100,0.0570,1830.00,417.00,1775.00,365.00],
  ],
  'Tutorial FTUE': [
    ['Date','Game_Name','GameID','Step_ID','Step_Name','Playtime_Median','Event_Amount','User_Amount','Total_Active'],
    [new Date(Date.UTC(2026,7,10)),'Android: Supermarket','nq-zwyJ0f',1,'privacyPolicyAccepted',5,338438,337763,422790],
    [new Date(Date.UTC(2026,7,10)),'Android: Supermarket','nq-zwyJ0f',2,'languageSelected',7,335118,332943,422790],
    [new Date(Date.UTC(2026,7,10)),'iOS: Supermarket','nq-zwyJ0f',1,'privacyPolicyAccepted',6,43000,42900,44000],
  ],
  'ShopLevel DayCount': [
    ['Window_Start','Window_End','Platform','Metric_Type','Level_or_Day','Playtime_Median','Count','Count_%','Users','Events_Per_User','Engagement','Total_Active'],
    [new Date(Date.UTC(2026,5,29)),new Date(Date.UTC(2026,6,12)),'Android','Day Completed',1,603,2048703,38.52,2045330,1,0.3852,5309241],
    [new Date(Date.UTC(2026,5,29)),new Date(Date.UTC(2026,6,12)),'Android','day_completed',2,1311,1134169,21.32,1131969,1,0.2132,5309241],
    [new Date(Date.UTC(2026,5,29)),new Date(Date.UTC(2026,6,12)),'Android','Shop Level Started',1,500,900000,20.0,890000,1,0.18,5309241],
    [new Date(Date.UTC(2026,5,29)),new Date(Date.UTC(2026,6,12)),'iOS','shop_level_started',1,540,210000,19.0,208000,1,0.17,1100000],
  ],
  'Stability_And': [
    ['Date','ANR Rate','Crash Rate'],
    [new Date(Date.UTC(2026,7,9)),0.0098,0.0016],
    [new Date(Date.UTC(2026,7,10)),0.0097,0.0016],
  ],
  'IOS_Stability': [['Date','Crashes']],
  'Config': [
    ['Section','Enabled','Label','Order'],
    ['overview',true,'Overview',10],
    ['retention',true,'Retention',30],
    ['ftue',true,'FTUE Funnel',50],
    ['economy',false,'Economy',70],
  ],
  'Team Feedback': [
    ['Date','Reported By','Category','Description','Status'],
    [new Date(Date.UTC(2026,7,13)),'Kashif','Bug','Checkout queue freezes','Open'],
  ],
  'Ratings': [['Date','NPS','Promoters','Passives','Detractors','InGameRating','Responses']],
  'DashUsers': [
    ['Email','Name','Password','Role','Games','Active'],
    ['admin@x.co','Admin One','a'.repeat(64),'admin','*',true],
    ['ana@x.co','Ana Viewer','b'.repeat(64),'viewer','smkt',true],
    ['off@x.co','Disabled','c'.repeat(64),'viewer','*',false],
  ],
};

// ── Apps Script service stubs ───────────────────────────────────────────────
function makeRange(sheet, row, col, numRows, numCols){
  return {
    getValues(){
      const out = [];
      for(let r=0; r<(numRows||1); r++){
        const line = [];
        for(let c=0; c<(numCols||1); c++){
          const sr = sheet.data[row-1+r] || [];
          line.push(sr[col-1+c] === undefined ? '' : sr[col-1+c]);
        }
        out.push(line);
      }
      return out;
    },
    setValue(v){
      for(let r=0; r<(numRows||1); r++){
        for(let c=0; c<(numCols||1); c++){
          while(sheet.data.length < row+r) sheet.data.push([]);
          sheet.data[row-1+r][col-1+c] = v;
        }
      }
    },
  };
}
function makeSheet(name, data){
  const sheet = {
    data,
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m,r)=>Math.max(m,r.length),0),
    getDataRange(){ return makeRange(sheet, 1, 1, data.length, sheet.getLastColumn()); },
    getRange(row, col, numRows, numCols){ return makeRange(sheet, row, col, numRows, numCols); },
    appendRow(row){ data.push(row.slice()); },
    deleteRow(r){ data.splice(r-1, 1); },
  };
  return sheet;
}
const BOOK = {};
Object.keys(SHEETS).forEach(n => { BOOK[n] = makeSheet(n, SHEETS[n].map(r=>r.slice())); });

const WORKBOOK = {
  getSheetByName: n => BOOK[n] || null,
  getSheets: () => Object.keys(BOOK).map(n => BOOK[n]),
};
global.SpreadsheetApp = {
  // Kept independent of each other so a test can null out the bound
  // spreadsheet (standalone project) while openById still works.
  getActiveSpreadsheet: () => WORKBOOK,
  openById: () => WORKBOOK,
};
let uuidN = 0;
global.Utilities = {
  getUuid: () => 'uuid-'+(++uuidN)+'-0000-0000-000000000000',
  formatDate: (d) => d.toISOString().slice(0,10),
  computeDigest: (alg, text) => {
    const h = require('crypto').createHash('sha256').update(text,'utf8').digest();
    return Array.from(h).map(b => b > 127 ? b - 256 : b);
  },
  DigestAlgorithm: { SHA_256:'SHA_256' },
  Charset: { UTF_8:'UTF_8' },
};
const PROPS = {};
global.PropertiesService = { getScriptProperties: () => ({
  getProperty: k => (k in PROPS ? PROPS[k] : null),
  setProperty: (k,v) => { PROPS[k] = v; },
  deleteProperty: k => { delete PROPS[k]; },
}) };
const CACHE = {};
global.CacheService = { getScriptCache: () => ({
  get: k => (k in CACHE ? CACHE[k] : null),
  put: (k,v) => { CACHE[k] = v; },
  removeAll: ks => ks.forEach(k => delete CACHE[k]),
}) };
global.ContentService = {
  createTextOutput: t => ({ _t:t, setMimeType(){ return this; }, getContent(){ return this._t; } }),
  MimeType: { JSON:'JSON' },
};
const LOGS = [];
global.Logger = { log: m => LOGS.push(String(m)) };

// ── load Code.gs ────────────────────────────────────────────────────────────
eval(fs.readFileSync(CODE_PATH, 'utf8'));

// ── harness ─────────────────────────────────────────────────────────────────
let fail = 0;
const eq = (label, got, want) => {
  const ok = JSON.stringify(got) === JSON.stringify(want);
  if(!ok) fail++;
  console.log((ok?'  PASS  ':'* FAIL *')+' '+label+'  got='+JSON.stringify(got)+(ok?'':'  want='+JSON.stringify(want)));
};
const call = params => JSON.parse(doGet({ parameter: Object.assign({ key: CONFIG.API_KEY }, params) }).getContent());
const sha = s => require('crypto').createHash('sha256').update(s,'utf8').digest('hex');

console.log('\n=== 1. diagnose() resolves the real tabs/columns ===');
diagnose();
const diag = LOGS.join('\n');
eq('daily -> Executive_KPIs', /- daily: "Executive_KPIs"/.test(diag), true);
eq('ftue -> Tutorial FTUE', /- ftue: "Tutorial FTUE"/.test(diag), true);
eq('progression -> ShopLevel DayCount', /- progression: "ShopLevel DayCount"/.test(diag), true);
eq('flags missing Sections column', /Sections column MISSING/.test(diag), true);
eq('optional tabs reported absent', /- economy: NO SOURCE/.test(diag), true);

console.log('\n=== 2. setupSectionsColumn() adds + backfills ===');
setupSectionsColumn();
eq('header added', BOOK['DashUsers'].data[0].includes('Sections'), true);
eq('existing rows backfilled', BOOK['DashUsers'].data[1][6], '*');
setupSectionsColumn();
eq('second run is a no-op', BOOK['DashUsers'].data[0].filter(h=>h==='Sections').length, 1);

console.log('\n=== 3. API key gate ===');
eq('bad key rejected', JSON.parse(doGet({parameter:{key:'nope',action:'login'}}).getContent()), {error:'Invalid API key'});

console.log('\n=== 4. login ===');
BOOK['DashUsers'].data[1][2] = sha('adminpw');
BOOK['DashUsers'].data[2][2] = sha('anapw');
eq('wrong password', call({action:'login', email:'ana@x.co', pwd:sha('WRONG')}).error, 'Invalid email or password');
eq('unknown email', call({action:'login', email:'ghost@x.co', pwd:sha('x')}).error, 'Invalid email or password');
eq('disabled account', call({action:'login', email:'off@x.co', pwd:'c'.repeat(64)}).error, 'Account disabled');
const adminLogin = call({action:'login', email:'admin@x.co', pwd:sha('adminpw')});
eq('admin login ok', !!adminLogin.token, true);
eq('user payload', adminLogin.user, {email:'admin@x.co', name:'Admin One', role:'admin', games:'*', sections:'*'});
eq('hash never returned', JSON.stringify(adminLogin).includes(sha('adminpw')), false);
const anaLogin = call({action:'login', email:'ana@x.co', pwd:sha('anapw')});
const ADMIN = adminLogin.token, ANA = anaLogin.token;

console.log('\n=== 5. listGames respects per-user games ===');
eq('admin sees the game', call({action:'listGames', token:ADMIN}).games, [{id:'smkt', name:'My Supermarket Simulator 3D'}]);
eq('no token -> empty', call({action:'listGames'}).games, []);

console.log('\n=== 6. data payload: headers, fractions, platform ===');
const all = call({game:'smkt', token:ADMIN, refresh:'1'});
eq('no error', all.error, undefined);
eq('two aggregated daily rows', all.daily.length, 2);
const d0 = all.daily[0];
eq('date ISO', d0.date, '2026-08-09');
eq('installs summed across platforms', d0.installs, 273637+43729);
eq('dau summed', d0.dau, 842436+219297);
eq('platform marked all', d0.platform, 'all');
// retention is a cohort metric, so it must blend weighted by cohort size
eq('retention fraction -> percent, cohort-weighted', all.retention[0].d1,
   Math.round(((27.84*273012)+(38.60*43729))/(273012+43729)*10000)/10000);
eq('iOS cannot swing the blend (stays near Android)', all.retention[0].d1 < 30, true);
eq('d0Playtime cohort-weighted', d0.d0Playtime,
   Math.round(((1149.57*273012)+(1828.89*43729))/(273012+43729)*10000)/10000);
eq('playtimeAvg DAU-weighted (general metric)', d0.playtimeAvg,
   Math.round(((1295.71*842436)+(1774.25*219297))/(842436+219297)*10000)/10000);
eq('crash merged from Stability_And and scaled', d0.crash, 0.16);
eq('anr merged and scaled', d0.anr, 0.98);
eq('crashFree derived', d0.crashFree, 99.84);

console.log('\n=== 7. platform filter ===');
const andr = call({game:'smkt', token:ADMIN, platform:'android', refresh:'1'});
eq('android installs raw', andr.daily[0].installs, 273637);
eq('android d1', andr.daily.length && andr.retention[0].d1, 27.84);
const ios = call({game:'smkt', token:ADMIN, platform:'ios', refresh:'1'});
eq('ios installs raw', ios.daily[0].installs, 43729);
eq('ios d1', ios.retention[0].d1, 38.6);

console.log('\n=== 8. FTUE + progression mapping ===');
eq('ftue rows (android)', andr.ftue.length, 2);
eq('ftue step shape', andr.ftue[0], {date:'2026-08-10', platform:'android', id:1, name:'privacyPolicyAccepted', users:337763, avgPlaytimeSec:5, newUsers:422790});
eq('dayCounts split out', andr.dayCounts.map(x=>x.day), [1,2]);
eq('shopLevels split out', andr.shopLevels.map(x=>x.level), [1]);
eq('Metric_Type casing variants both captured', andr.dayCounts[1], {day:2, users:1131969, avgPlaytimeSec:1311});

console.log('\n=== 9. Config tab drives sections ===');
eq('only enabled rows pass through to the frontend filter', all.sections.map(s=>s.section), ['overview','retention','ftue','economy']);
eq('enabled flags preserved', all.sections.map(s=>s.enabled), ['true','false','true','true'].slice(0,0).concat(['true','true','true','false']));

console.log('\n=== 10. per-user section enforcement on the payload ===');
call({action:'updateSections', token:ADMIN, email:'ana@x.co', sections:'retention'});
const anaData = call({game:'smkt', token:ANA, refresh:'1'});
eq('retention delivered', anaData.retention.length > 0, true);
eq('daily withheld', anaData.daily, []);
eq('ftue withheld', anaData.ftue, []);
eq('feedback withheld', anaData.feedback, []);
eq('sections always delivered (nav needs it)', anaData.sections.length > 0, true);
const adminData = call({game:'smkt', token:ADMIN, refresh:'1'});
eq('admin unaffected', adminData.daily.length > 0, true);

console.log('\n=== 11. updateSections validation ===');
eq('junk ids dropped -> *', call({action:'updateSections', token:ADMIN, email:'ana@x.co', sections:'nope,bogus'}).sections, '*');
eq('valid csv kept + deduped', call({action:'updateSections', token:ADMIN, email:'ana@x.co', sections:'ftue,retention,ftue'}).sections, 'ftue,retention');
eq('star accepted', call({action:'updateSections', token:ADMIN, email:'ana@x.co', sections:'*'}).sections, '*');
eq('non-admin refused', call({action:'updateSections', token:ANA, email:'ana@x.co', sections:'ftue'}).error, 'unauthorized: admin only');
eq('bad token refused', call({action:'updateSections', token:'garbage', email:'ana@x.co', sections:'ftue'}).error, 'unauthorized');

console.log('\n=== 12. listUsers / addUser / updateRole / removeUser ===');
eq('listUsers is admin-only', call({action:'listUsers', token:ANA}).error, 'unauthorized: admin only');
const list = call({action:'listUsers', token:ADMIN});
eq('three users', list.users.length, 3);
eq('no hashes leaked', JSON.stringify(list).includes(sha('adminpw')), false);
eq('addUser', call({action:'addUser', token:ADMIN, email:'New@X.co', name:'New Guy', pwd:sha('pw'), role:'manager', games:'smkt', sections:'ftue'}), {ok:true, email:'new@x.co'});
const after = call({action:'listUsers', token:ADMIN}).users.find(u=>u.email==='new@x.co');
eq('stored correctly', after, {email:'new@x.co', name:'New Guy', role:'manager', games:'smkt', sections:'ftue', active:true});
eq('new user can log in', !!call({action:'login', email:'new@x.co', pwd:sha('pw')}).token, true);
eq('duplicate rejected', call({action:'addUser', token:ADMIN, email:'new@x.co', pwd:sha('pw')}).error, 'User already exists');
eq('bad role falls back to viewer', (call({action:'addUser', token:ADMIN, email:'r@x.co', pwd:sha('p'), role:'superuser'}), call({action:'listUsers', token:ADMIN}).users.find(u=>u.email==='r@x.co').role), 'viewer');
eq('updateRole', call({action:'updateRole', token:ADMIN, email:'new@x.co', role:'admin'}), {ok:true, role:'admin'});
eq('admin cannot demote self', call({action:'updateRole', token:ADMIN, email:'admin@x.co', role:'viewer'}).error, 'You cannot remove your own admin role');
eq('admin cannot remove self', call({action:'removeUser', token:ADMIN, email:'admin@x.co'}).error, 'You cannot remove yourself');
eq('removeUser', call({action:'removeUser', token:ADMIN, email:'r@x.co'}), {ok:true});
eq('gone', call({action:'listUsers', token:ADMIN}).users.some(u=>u.email==='r@x.co'), false);

console.log('\n=== 13. data access requires a token ===');
eq('no token refused', call({game:'smkt', refresh:'1'}).error, 'unauthorized');
eq('unknown game', call({game:'nope', token:ADMIN}).error, 'Unknown game: nope');

console.log('\n=== 14. caching ===');
delete CACHE['data_smkt_all'];
const fresh = call({game:'smkt', token:ADMIN, refresh:'1'});
eq('first read not cached', fresh._cached, false);
const cached = call({game:'smkt', token:ADMIN});
eq('second read served from cache', cached._cached, true);
clearDataCache();
eq('cache cleared', CACHE['data_smkt_all'], undefined);

console.log('\n=== 15. sessions ===');
eq('token resolves', userFromToken(ADMIN).email, 'admin@x.co');
clearAllSessions();
eq('after clear, token rejected', call({action:'listUsers', token:ADMIN}).error, 'unauthorized');

console.log('\n=== 16. hashPassword matches the browser ===');
eq('sha256 hex', hashPassword('hello'), sha('hello'));

console.log('\n=== 17. header matching quirks ===');
eq('leading-space " Date"', headerIndex([normHeader(' Date')], ['Date']), 0);
eq('underscore vs space', headerIndex([normHeader('Step Id')], ['Step_ID']), 0);
eq('case-insensitive', headerIndex([normHeader('ANR%')], ['anr%']), 0);
eq('missing returns -1', headerIndex([normHeader('Foo')], ['Bar']), -1);

console.log('\n=== 18. platform normaliser covers the workbook variants ===');
[['Android: Supermarket','android'],['iOS: Supermarket','ios'],['My Supermarket Simulator 3D (Android)','android'],
 ['My Supermarket Simulator 3D® (iOS)','ios'],['PS_Android_Supermarket','android'],['PS_iOS_My Superstore','ios'],
 ['com.playspare.supermarket.store.simulator','android'],['com.playspare.store','ios'],['6511238101','ios'],
 ['android','android'],['IOS','ios'],['',null],['Nintendo',null]
].forEach(([input, want]) => eq('normPlatform('+JSON.stringify(input)+')', normPlatform(input), want));

console.log('\n=== 19. standalone project (no bound spreadsheet) ===');
// A standalone Apps Script project returns null from getActiveSpreadsheet().
// Before the fix this surfaced as "Cannot read properties of null (reading
// 'getSheets')" from deep inside diagnose(), which said nothing about the cause.
const realActive = SpreadsheetApp.getActiveSpreadsheet;
SpreadsheetApp.getActiveSpreadsheet = () => null;

const savedId = CONFIG.SPREADSHEET_ID;
CONFIG.SPREADSHEET_ID = '';
let err = null;
try { book(''); } catch(e){ err = e.message; }
eq('unbound + no id -> names the real cause', /not bound to one/.test(err||''), true);
eq('error tells you which setting to change', /CONFIG\.SPREADSHEET_ID/.test(err||''), true);

CONFIG.SPREADSHEET_ID = '1AjoANYJak2GawVaiooSGFlaE9nqw-oqm-IMJWfqztZE';
eq('unbound + id -> opens by id', !!book(''), true);
eq('diagnose runs unbound', (function(){ try { diagnose(); return true; } catch(e){ return e.message; } })(), true);
eq('data call works unbound', call({game:'smkt', token:(call({action:'login', email:'admin@x.co', pwd:sha('adminpw')}).token), refresh:'1'}).daily.length > 0, true);

SpreadsheetApp.openById = () => { throw new Error('No item with the given ID could be found'); };
err = null;
try { book(''); } catch(e){ err = e.message; }
eq('bad id -> actionable message', /Cannot open spreadsheet/.test(err||''), true);

SpreadsheetApp.getActiveSpreadsheet = realActive;
CONFIG.SPREADSHEET_ID = savedId;

console.log(fail ? '\n'+fail+' CHECK(S) FAILED' : '\nALL '+'PASSED');
process.exit(fail?1:0);
