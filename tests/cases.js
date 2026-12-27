const p = { uuid: match.completions[0].uuid, name: 'ExampleRunner' };
const r = record_(match, p, 'active'),
  t = timings_(r);
assert.equal(r.finish, 475252);
assert.equal(t.route, 'Bastion first');
assert.equal(t.times.filter(Boolean).length, 7);
assert.equal(Math.round(t.segments.reduce((a, b) => a + b[5], 0) * dayMs), 475252);
assert.equal(record_(match, { uuid: match.players.find((x) => x.uuid !== p.uuid).uuid }), null);
const reverse = timings_({
  ...r,
  timeline: [
    [0, events[2], 100],
    [1, events[1], 500],
    [2, events[2], 200],
  ],
});
assert.equal(reverse.route, 'Fortress first');
assert.equal(reverse.segments[1][5], 400 / dayMs);
assert.equal(reverse.times[0], '');
let history = list,
  details = { [match.id]: match },
  fail = false;
api_ = (path) => {
  if (path === '/users/ExampleRunner') return { uuid: p.uuid, nickname: p.name };
  if (path.startsWith('/matches?')) return list;
  if (path.startsWith('/matches/')) {
    if (fail) throw Error('rate limited');
    return details[path.split('/')[2]];
  }
  let season = +path.match(/season=(\d+)/)[1],
    count = +path.match(/count=(\d+)/)[1],
    before = +(path.match(/before=(\d+)/)?.[1] || Infinity);
  return history.filter((m) => m.season === season && m.id < before).slice(0, count);
};
dash('C5').setValue(p.name);
const c = tab('Catch Up'),
  h = tab('Match History'),
  e = tab('Exclusions');
importLatest();
importLatest();
assert.equal(read_().length, 1);
assert.equal(tab('Timeline').getLastRow(), r.timeline.length + 1);
h.getRange('B2').setValue('Exclude');
refreshViews();
importLatest();
assert.equal(h.getLastRow(), 1);
assert.equal(e.getLastRow(), 2);
e.getRange('B2').setValue('Restore');
refreshViews();
assert.equal(h.getLastRow(), 2);
function add(id, season, finish = true) {
  details[id] = { ...match, id, season, completions: finish ? match.completions : [] };
  history.push({ id, date: match.date, season, type: 3 });
  history.sort((a, b) => b.id - a.id);
}
add(match.id + 2, 12, false);
add(match.id + 1, 12);
add(match.id - 1, 11);
importLatest();
assert.equal(read_().length, 1);
c.getRange('B1').setValue('Last N matches');
c.getRange('D1').setValue(4);
catchUp();
assert.equal(c.getLastRow(), 9);
cancelReview();
assert.equal(checkpoint_(p.uuid), null);
catchUp();
c.getRange('B8').setValue('Exclude');
confirmReview();
assert.equal(h.getLastRow(), 3);
assert.equal(e.getLastRow(), 2);
e.getRange('B2').setValue('Restore');
refreshViews();
assert.equal(c.getLastRow(), 8);
confirmReview();
assert.equal(h.getLastRow(), 4);
let mark = checkpoint_(p.uuid).id;
assert.equal(mark, match.id + 2);
add(mark + 1, 12);
c.getRange('B1').setValue('Since last catch-up');
fail = true;
assert.throws(catchUp);
fail = false;
assert.equal(checkpoint_(p.uuid).id, mark);
catchUp();
confirmReview();
assert.equal(h.getLastRow(), 5);
c.getRange('B1').setValue('Date range');
c.getRange('B2').setValue(new Date(match.date * 1000));
c.getRange('D2').setValue(new Date(match.date * 1000));
catchUp();
confirmReview();
assert.equal(h.getLastRow(), 5);
for (let i = 2; i < 49; i++) add(mark + i, 12);
c.getRange('B1').setValue('Since last catch-up');
catchUp();
assert(!searchState_().done);
assert.throws(confirmReview);
catchUp();
confirmReview();
assert.equal(h.getLastRow(), 52);
console.log(
  'Passed synthetic match, alternate route, DNF, duplicates, exclusions, restore, all ranges, mixed seasons, retries and batch resume',
);
assert.equal(t.times[0] * dayMs, 60000);
assert.equal(t.times[2] * dayMs, 180000);
assert.equal(t.times.length, 7);
assert.equal(r.timeline.length, 7);
const manifest = JSON.parse(fs.readFileSync('version.json', 'utf8'));
assert.equal(manifest.version, VERSION);
assert.equal(manifest.project, REPOSITORY);
assert(compareVersions_('1.10.0', '1.9.9') > 0);
assert(compareVersions_('1.0.9', '1.1.0') < 0);
for (const bad of ['v1.0.0', null, {}, '01.2.3', '1.2.3-beta', '1.2.3/other'])
  assert.throws(() => versionParts_(bad));
let payload = manifest,
  calls = 0,
  code = 200;
globalThis.UrlFetchApp = {
  fetch(url, options) {
    assert.equal(
      url,
      'https://raw.githubusercontent.com/myerDOT/MCSR-private-room-tracker/main/version.json',
    );
    assert.equal(options.followRedirects, false);
    calls++;
    return { getResponseCode: () => code, getContentText: () => JSON.stringify(payload) };
  },
};
assert.equal(latestRelease_().status, 'Up to date');
payload = { ...manifest, version: '2.0.0', notes: '=untrusted', source: 'https://example.invalid' };
assert.equal(latestRelease_().source, PROJECT + '/blob/v2.0.0/Tracker.gs');
assert(latestRelease_().newer);
payload = { ...manifest, project: 'unknown' };
assert.throws(latestRelease_);
code = 404;
assert.throws(latestRelease_);
payload = manifest;
code = 200;
const before = JSON.stringify(read_()),
  markBefore = checkpoint_(p.uuid).id;
const updates = tab('Updates');
updates.getRange('B2').setValue('GitHub updates');
updates.getRange('C5').setValue(VERSION);
updates.getRange('C6').setValue('Off');
calls = 0;
autoCheck_();
assert.equal(calls, 0);
updates.getRange('C6').setValue('On');
autoCheck_();
autoCheck_();
assert.equal(calls, 1);
assert.equal(updates.getRange('C8').getValue(), 'Up to date');
code = 503;
checkForUpdates();
assert.match(updates.getRange('C8').getValue(), /failed/);
assert.equal(JSON.stringify(read_()), before);
assert.equal(checkpoint_(p.uuid).id, markBefore);
console.log(
  'Passed version ordering, malformed releases, fixed GitHub URLs, opt-in checks, daily limit and failure isolation',
);

// Run the actual installer on an empty workbook, then simulate a v1.0 upgrade.
installHarness();
setupTracker();
assert.equal(tab('Match History').getRange('K1').getValue(), 'Player UUID');
assert.equal(tab('Catch Up').getRange('B7').getValue(), 'Decision');
assert.equal(tab('Updates').getRange('C5').getValue(), VERSION);
assert.equal(tab('Updates').getRange('C6').getValue(), 'Off');
assert.equal(tab('Dashboard').getImages().length, 2);
assert.equal(tab('Catch Up').getImages().length, 3);
dash('C5').setValue(p.name);
const archived = { ...r, id: r.id + 20, state: 'archived' };
save_([r, archived]);
render_([r, archived]);
const stored = JSON.stringify(read_());
tab('Updates').getRange('B2').setValue('Tracker updates');
tab('Updates').getRange('C5').setValue('1.0.0');
setupTracker();
setupTracker();
assert.equal(JSON.stringify(read_()), stored);
assert.equal(tab('Updates').getRange('C5').getValue(), VERSION);
assert.equal(tab('Dashboard').getImages().length, 2);
assert.equal(tab('Catch Up').getImages().length, 3);
assert.equal(dash('C5').getValue(), p.name);
assert.equal(tab('Exclusions').getRange('A2').getValue(), archived.id);
assert.equal(tab('Match History').getRange('A2').getValue(), r.id);
assert.equal(checkpoint_(p.uuid).id, markBefore);
console.log('Passed blank setup, v1.0 migration, button reuse and saved record preservation');
assert.equal(tab('Match History').getRange('J1').getValue(), 'VOD');
assert.equal(tab('Statistics').chartCount, 5);
assert.equal(tab('Statistics').getRange('D60').getValue(), 'Share of whole run');
assert.equal(tab('Statistics').getRange('B69').getValue(), 'Average eligible finish');
assert.match(tab('Statistics').getRange('D42').getValue(), /Y2:Y/);
assert.match(tab('Stats Data').getRange(2, 25).getValue(), /H2:H-G2:G/);
render_([{ ...r, url: '', nether: '', timeline: [] }]);
assert.equal(tab('Match History').getRange('J2').getValue(), '-');
assert.equal(tab('Splits').getRange('C2').getValue(), '-');
assert.equal(JSON.stringify(read_()), stored);
console.log('Passed statistics setup, chart reuse, timing source and missing values');
