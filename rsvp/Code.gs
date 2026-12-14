// Defaults for the Settings tab. Edit values in the Sheet, not here. Times are Philippine time.
const DEFAULTS = {
  title: 'Gender Reveal', subtitle: 'Boy or girl?',
  welcome: 'We would love to celebrate this special moment with you as we welcome our little one.',
  event_start: '2026-12-19 16:00', rsvp_closes: '2026-12-16 23:59',
  venue: 'Carranza Store', address: 'Taytay, Rizal',
  extra_title: 'Gift ideas',
  extra_text: 'Only if you wish: diapers, wipes, baby clothes, blankets, bath essentials, feeding essentials and toys.',
  max_companions: '', color_1: '#fbd9e4', color_2: '#d3ebfb'
};
const toTime = s => Date.parse(String(s).trim().replace(' ', 'T') + ':00+08:00');

function getConfig() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  const cfg = Object.assign({}, DEFAULTS);
  sh.getDataRange().getDisplayValues().slice(1).forEach(r => { if (r[0] in cfg) cfg[r[0]] = r[1]; });
  if (isNaN(toTime(cfg.event_start)) || isNaN(toTime(cfg.rsvp_closes))) throw new Error('Use YYYY-MM-DD HH:MM in Settings.');
  return cfg;
}
const HEAD = ['Submitted at','Attendee name','Attendance','Bringing companion','Companion count','Companion names','Total party size','Organizer notes'];

// Run once. Then add ORGANIZER_PIN (6+ digits) in Project Settings > Script properties.
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Responses') || ss.insertSheet('Responses');
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (!ss.getSheetByName('Settings')) {
    const st = ss.insertSheet('Settings');
    const rows = [['Setting', 'Value']].concat(Object.entries(DEFAULTS));
    st.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
    st.setColumnWidth(1, 150).setColumnWidth(2, 500);
  }
}

function doGet(e) {
  const page = e && e.parameter.page === 'dashboard' ? 'Dashboard' : 'Index';
  const t = HtmlService.createTemplateFromFile(page);
  t.url = ScriptApp.getService().getUrl();
  return t.evaluate().setTitle(getConfig().title + ' RSVP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function validateRsvp(input, now, cfg) {
  const fail = error => ({ok: false, error: error});
  const safe = s => { s = String(s || '').trim().slice(0, 5000); return /^[=+\-@]/.test(s) ? "'" + s : s; };
  if (now >= toTime(cfg.rsvp_closes) + 60000) return fail('RSVPs are closed.');
  const name = safe(input.name);
  if (!name) return fail('Enter your name.');
  if (typeof input.attending !== 'boolean') return fail('Choose whether you will attend.');
  const count = input.attending ? Number(input.count) : 0;
  if (!Number.isInteger(count) || count < 0) return fail('Enter a whole number of companions, or 0.');
  if (cfg.max_companions !== '' && count > Number(cfg.max_companions)) return fail('Companion limit is ' + cfg.max_companions + '.');
  const names = count ? safe(input.names) : '';
  if (count && !names) return fail('Enter your companions’ names.');
  return {ok: true, row: [new Date(now), name, input.attending ? 'Yes' : 'No',
    !input.attending ? 'Not applicable' : count ? 'Yes' : 'No',
    count, names, input.attending ? count + 1 : 0, '']};
}

function submitRsvp(input) {
  const result = validateRsvp(input, Date.now(), getConfig());
  if (!result.ok) return result;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    SpreadsheetApp.getActive().getSheetByName('Responses').appendRow(result.row);
  } finally {
    lock.releaseLock();
  }
  return {ok: true};
}

function getDashboard(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 10) return {ok: false, error: 'Too many wrong PINs. Try again in 10 minutes.'};
  const real = PropertiesService.getScriptProperties().getProperty('ORGANIZER_PIN');
  if (!real || String(pin) !== real) {
    cache.put('fails', String(fails + 1), 600);
    return {ok: false, error: 'Wrong PIN.'};
  }
  const rows = SpreadsheetApp.getActive().getSheetByName('Responses').getDataRange().getValues().slice(1);
  return {ok: true, rows: rows.filter(r => r[1]).map(r => ({
    name: String(r[1]), attending: r[2] === 'Yes', count: Number(r[4]) || 0, names: String(r[5])}))};
}

function runTests() {
  const t = toTime('2026-12-15 12:00');
  const check = (c, m) => { if (!c) throw new Error(m); };
  const run = (o, now, extra) => validateRsvp(Object.assign({name: 'Ana', attending: true, count: 2, names: 'Ben, Cara'}, o), now || t, Object.assign({}, DEFAULTS, extra));
  check(run().row[6] === 3, 'party size');
  check(run({attending: false}).row[6] === 0, 'declined');
  check(!run({name: ' '}).ok, 'blank name');
  check(!run({names: ''}).ok, 'missing names');
  check(!run({count: 1.5}).ok, 'fraction');
  check(!run({}, toTime('2026-12-17 00:00')).ok, 'closed');
  check(!run({}, t, {max_companions: '1'}).ok, 'limit');
  Logger.log('ALL PASSED');
}
