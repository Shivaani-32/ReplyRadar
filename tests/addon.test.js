const test = require('node:test');
const assert = require('node:assert/strict');

const core = require('../src/core.js');
global.RRCore = core;

// Minimal GAS stubs
global.Logger = { log: () => {} };
global.Session = { getScriptTimeZone: () => 'Asia/Kolkata', getActiveUser: () => ({ getEmail: () => 'me@example.com' }) };
global.Utilities = {
  computeDigest: () => [1], DigestAlgorithm:{SHA_256:'SHA_256'}, Charset:{UTF_8:'UTF_8'},
  formatDate: (d,tz,fmt) => { const iso=new Date(d).toISOString(); if(fmt==='yyyy-MM-dd') return iso.slice(0,10); return iso.replace('T',' ').slice(0,19); }
};
function makeSheet(){const rows=[];return {name:'',rows,getLastRow(){return rows.length;},getLastColumn(){return (rows[0]||[]).length;},appendRow(r){rows.push(r.slice());},getRange(r,c,nr,nc){const out=[];for(let i=r-1;i<r-1+nr;i++){const src=rows[i]||[];const o=[];for(let j=c-1;j<c-1+nc;j++) o.push(src[j]===undefined?'':src[j]); out.push(o);}return {getValues(){return out.map(x=>x.slice());},setValues(vals){for(let i=0;i<vals.length;i++){const rr=r-1+i; if(!rows[rr]) rows[rr]=[]; for(let j=0;j<vals[i].length;j++) rows[rr][c-1+j]=vals[i][j];}}};},deleteRows(s,n){rows.splice(s-1,n);},deleteRow(p){rows.splice(p-1,1);},setFrozenRows(){}};}
const sheets={}; const ss={getId:()=>'id',getUrl:()=>'u',getSheetByName:(n)=>sheets[n]||null,insertSheet:(n)=>{sheets[n]=makeSheet(); sheets[n].name=n; return sheets[n];},getSheets:()=>Object.values(sheets),deleteSheet:(s)=>{delete sheets[s.name];}};
global.SpreadsheetApp={create:()=>ss,openById:()=>ss};
const props={}; global.PropertiesService={getScriptProperties:()=>({getProperty:(k)=>props[k]||null,setProperty:(k,v)=>{props[k]=v;},deleteProperty:(k)=>{delete props[k];}})};

global.ScriptApp = {
  AuthMode:{FULL:'FULL'}, AuthorizationStatus:{NOT_REQUIRED:'NOT_REQUIRED', REQUIRED:'REQUIRED'},
  getAuthorizationInfo: () => ({ getAuthorizationStatus: () => 'NOT_REQUIRED' }),
  getProjectTriggers: () => [],
  newTrigger: () => { throw new Error('not stubbed'); },
  WeekDay: { SUNDAY:'SUNDAY' }
};
global.GmailApp = { getUserLabelByName: () => null };
global.CalendarApp = { getDefaultCalendar: () => ({}) };
global.LockService = { getScriptLock: () => ({ tryLock: ()=>true, releaseLock: ()=>{} }) };

const RRStore = require('../src/store.js');
global.RRStore = RRStore;

// Stub RR setup for addon
global.RR = { setup: () => 'ok' };

// Load addon
delete require.cache[require.resolve('../src/addon.js')];
const RRAddon = require('../src/addon.js');
global.RRAddon = RRAddon;

test('manifest has Gmail add-on homepage and one-button function', () => {
  const manifest = JSON.parse(require('fs').readFileSync(require('path').join(__dirname,'../appsscript.json'),'utf8'));
  assert.equal(manifest.addOns.common.homepageTrigger.runFunction, 'buildAddOnHomepage');
  assert.equal(manifest.addOns.gmail.homepageTrigger.runFunction, 'buildAddOnHomepage');
  assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/gmail.addons.execute'));
  assert.ok(manifest.oauthScopes.includes('https://www.googleapis.com/auth/gmail.modify'));
});

test('safeStatus_ reports not authorized when auth required', () => {
  const old = ScriptApp.getAuthorizationInfo;
  ScriptApp.getAuthorizationInfo = () => ({ getAuthorizationStatus: () => 'REQUIRED' });
  const status = RRAddon.safeStatus_();
  assert.equal(status.gmail, 'Authorization required');
  assert.equal(status.triggers, 'Authorization required');
  ScriptApp.getAuthorizationInfo = old;
});

test('safeStatus_ reports connected/configured when authorized and triggers exist', () => {
  ScriptApp.getProjectTriggers = () => [
    { getHandlerFunction: () => 'runScheduledJobs' },
  ];
  RRStore.getOrCreateSpreadsheet_();
  RRStore.ensureConfigDefaults_();
  const status = RRAddon.safeStatus_();
  assert.match(status.triggers, /Configured/);
  assert.equal(status.sheets, 'Initialized');
  assert.equal(status.calendar, 'Connected');
});
