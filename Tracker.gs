/** @OnlyCurrentDoc */
const VERSION = '1.2.0';
const REPOSITORY = 'myerDOT/MCSR-private-room-tracker';
const RAW = 'https://raw.githubusercontent.com/' + REPOSITORY + '/';
const PROJECT = 'https://github.com/' + REPOSITORY;
const book = () => SpreadsheetApp.getActiveSpreadsheet();
const tab = (name) => book().getSheetByName(name);
const dash = (a) => tab('Dashboard').getRange(a);
const props = () => PropertiesService.getDocumentProperties();
const controls = ['Import Latest', 'Catch Up', 'Confirm', 'Cancel'];
const actions = ['importLatest', 'catchUp', 'confirmReview', 'cancelReview'];
const events = [
  'story.enter_the_nether',
  'nether.find_bastion',
  'nether.find_fortress',
  'projectelo.timeline.blind_travel',
  'story.follow_ender_eye',
  'story.enter_the_end',
];
const labels = [
  'Nether entry',
  'Bastion',
  'Fortress',
  'Blind travel',
  'Stronghold',
  'End entry',
  'Completion',
];
const dayMs = 86400000;
const key = (r) => r.uuid + ':' + r.id;
const dateKey = (d) => Utilities.formatDate(d, book().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
const requireOk = (ok, msg) => {
  if (!ok) throw new Error(msg);
};
function onOpen() {
  const menu = SpreadsheetApp.getUi().createMenu('Private Rooms');
  controls.forEach((t, i) => menu.addItem(t, actions[i]));
  menu
    .addSeparator()
    .addItem('Refresh views', 'refreshViews')
    .addItem('Install buttons', 'setupTracker')
    .addSeparator()
    .addItem('Check for updates', 'checkForUpdates')
    .addItem('Update settings', 'updateSettings')
    .addToUi();
}
function setupTracker() {
  if (!tab('Dashboard')) initializeBlank_();
  requireOk(
    tab('Dashboard') && tab('Timeline') && tab('Catch Up'),
    'Open the tracker spreadsheet first.',
  );
  for (const name of Object.keys(columns_())) {
    const sheet = tab(name);
    requireOk(
      sheet && sheet.getRange(name === 'Catch Up' ? 'A7' : 'A1').getValue() === 'Match ID',
      'Missing or incompatible tracker tab: ' + name,
    );
  }
  let db = tab('_Runs');
  if (!db) {
    requireOk(
      Object.keys(columns_()).every((n) => tab(n).getLastRow() <= (n === 'Catch Up' ? 7 : 1)),
      'Saved records are missing. Restore _Runs from your backup before continuing.',
    );
    db = book().insertSheet('_Runs');
    db.getRange('A1:B1').setValues([['Player and match', 'Saved record']]);
  }
  requireOk(
    db.getRange('B1').getValue() === 'Saved record',
    'Unexpected _Runs format. Check your backup.',
  );
  read_();
  db.hideSheet();
  tab('Timeline').hideSheet();
  onOpen();
  const images = buttonData_();
  const positions = [
    ['Dashboard', 2, 11],
    ['Dashboard', 3, 11],
    ['Catch Up', 1, 6],
    ['Catch Up', 2, 6],
    ['Catch Up', 3, 6],
  ];
  positions.forEach(([name, col, row], i) => {
    const s = tab(name),
      k = i === 4 ? 1 : i,
      tag = 'MCSR ' + controls[k];
    const prior = s.getImages().find((x) => x.getAltTextTitle() === tag);
    const blob = Utilities.newBlob(Utilities.base64Decode(images[k]), 'image/png', 'button.png');
    const img = prior || s.insertImage(blob, col, row, 2, 4);
    img.setAltTextTitle(tag).assignScript(actions[k]);
  });
  dash('B11:C11').clearContent();
  const header = tab('Match History').getRange('J1');
  if (header.getValue() === 'Twitch broadcast') header.setValue('VOD');
  installStatistics_();
  // An upgrade must never rewrite the match database or reapply stale dropdowns.
  updateSheet_();
  dash('C7').setValue(
    'Tracker ' + VERSION + ' ready.' + (dash('C5').getValue() ? '' : ' Enter your username in C5.'),
  );
  dash('B18').setValue('Version ' + VERSION);
  dash('C18').setValue('Private Rooms → Check for updates');
}
function api_(path) {
  const response = UrlFetchApp.fetch('https://api.mcsrranked.com' + path, {
    muteHttpExceptions: true,
    followRedirects: false,
  });
  const code = response.getResponseCode();
  requireOk(code !== 429, 'API rate limit. Wait a minute and retry the same action.');
  requireOk(
    code === 200,
    'MCSR returned HTTP ' + code + '. Check your username or try again later.',
  );
  const data = JSON.parse(response.getContentText());
  requireOk(
    data.status === 'success' && data.data != null,
    'No data returned. Check your username.',
  );
  return data.data;
}
function player_() {
  const name = dash('C5').getDisplayValue().trim();
  requireOk(/^[A-Za-z0-9_]{1,16}$/.test(name), 'Enter a Minecraft username in Dashboard C5.');
  const p = api_('/users/' + name);
  requireOk(/^[a-f0-9]{32}$/i.test(p.uuid), 'Player UUID unavailable.');
  const mark = checkpoint_(p.uuid);
  dash('C6').setValue(mark ? mark.label : 'No saved search');
  return { uuid: p.uuid, name: p.nickname };
}
function checkpoint_(uuid) {
  return JSON.parse(props().getProperty('mark' + uuid) || 'null');
}
function record_(m, p, state) {
  requireOk(
    m.type === 3 && Number.isInteger(m.id) && Number.isFinite(m.date),
    'Unexpected private room data.',
  );
  const own = (x) => x.uuid === p.uuid;
  const finish = (m.completions || []).find(own);
  if (!finish || !Number.isFinite(finish.time) || finish.time <= 0) return null;
  const timeline = [];
  (m.timelines || []).forEach((e, i) => {
    if (own(e)) timeline.push([i, e.type, e.time]);
  });
  const vod = (m.vod || []).find(own);
  return {
    id: m.id,
    uuid: p.uuid,
    name: p.name,
    state,
    date: m.date,
    season: m.season,
    overworld: m.seed?.overworld || m.seedType || '',
    nether: m.seed?.nether || m.bastionType || '',
    url: vod && /^https:\/\/([a-z0-9-]+\.)*twitch\.tv\//i.test(vod.url) ? vod.url : '',
    finish: finish.time,
    timeline,
  };
}
function timings_(r) {
  const times = events.map((type) => {
    const hits = r.timeline.filter(
      ([, t, ms]) => t === type && Number.isFinite(ms) && ms >= 0 && ms <= r.finish,
    );
    return hits.length ? Math.min(...hits.map((e) => e[2])) : null;
  });
  times.push(r.finish);
  const route =
    times[1] === null || times[2] === null
      ? 'Unknown'
      : times[1] === times[2]
        ? 'Simultaneous'
        : times[1] < times[2]
          ? 'Bastion first'
          : 'Fortress first';
  let last = 0,
    from = 'Start';
  const segments = times
    .map((ms, i) => ({ ms, to: labels[i] }))
    .filter((e) => e.ms !== null)
    .sort((a, b) => a.ms - b.ms)
    .map(({ ms, to }, i) => {
      const row = [r.id, r.name, i + 1, from, to, (ms - last) / dayMs, r.uuid];
      last = ms;
      from = to;
      return row;
    });
  return { route, segments, times: times.map((t) => (t === null ? '' : t / dayMs)) };
}
function capacity_(s, end) {
  const n = s.getMaxRows();
  if (end > n) s.insertRowsAfter(n, end - n + 50);
}
function read_() {
  const db = tab('_Runs');
  requireOk(db, 'Run setupTracker first.');
  const rows = db.getLastRow() - 1;
  return rows
    ? db
        .getRange(2, 2, rows, 1)
        .getValues()
        .map(([v]) => JSON.parse(v))
    : [];
}
// Save the source records before rebuilding any output. Clearing a cancelled
// search marks its pending records inactive and leaves committed runs intact.
function save_(rows) {
  const values = rows.map((r) => [key(r), JSON.stringify(r)]);
  requireOk(
    values.every((a) => a[1].length < 50000),
    'A timeline exceeds the Sheets cell limit.',
  );
  if (values.length) {
    const db = tab('_Runs');
    capacity_(db, values.length + 1);
    db.getRange(2, 1, values.length, 2).setValues(values);
    SpreadsheetApp.flush();
  }
}
function write_(name, start, width, rows, formats) {
  const s = tab(name),
    old = s.getLastRow();
  capacity_(s, start + rows.length);
  if (rows.length) {
    const safe = rows.map((row) =>
      row.map((x) => (typeof x === 'string' && x.startsWith('=') ? "'" + x : x)),
    );
    s.getRange(start, 1, rows.length, width).setValues(safe);
    formats.forEach(([col, n, fmt]) => s.getRange(start, col, rows.length, n).setNumberFormat(fmt));
    // Table dropdowns cover the first 101 rows. Extend validation outside the table.
    if (['Match History', 'Catch Up', 'Exclusions'].includes(name) && start + rows.length > 102) {
      const lists = {
        'Match History': ['Included', 'Exclude'],
        'Catch Up': ['Include', 'Exclude'],
        Exclusions: ['Excluded', 'Restore'],
      };
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(lists[name], true)
        .setAllowInvalid(false)
        .build();
      s.getRange(102, 2, start + rows.length - 102, 1).setDataValidation(rule);
    }
  }
  if (old >= start + rows.length)
    s.getRange(start + rows.length, 1, old - start - rows.length + 1, width).clearContent();
}
function render_(rows) {
  const active = [],
    review = [],
    excluded = [],
    splits = [],
    segments = [],
    timeline = [];
  for (const r of rows.slice().sort((a, b) => b.date - a.date || b.id - a.id)) {
    if (r.state === 'cancelled') continue;
    const common = [
      new Date(r.date * 1000),
      r.name,
      r.finish / dayMs,
      r.overworld || '-',
      r.nether || '-',
    ];
    if (r.state === 'pending') review.push([r.id, r.decision || 'Include', ...common, r.uuid]);
    if (['excluded', 'archived'].includes(r.state))
      excluded.push([r.id, 'Excluded', ...common, r.uuid]);
    if (['active', 'archived'].includes(r.state)) {
      for (const [index, type, ms] of r.timeline) timeline.push([r.id, r.uuid, index, type, ms]);
    }
    if (r.state !== 'active') continue;
    const t = timings_(r);
    active.push([r.id, 'Included', ...common, t.route, r.season ?? '-', r.url || '-', r.uuid]);
    splits.push([r.id, r.name, ...t.times.map((x) => (x === '' ? '-' : x)), r.uuid]);
    segments.push(...t.segments);
  }
  const duration = '[mm]:ss.000',
    fmt = [
      [3, 1, 'yyyy-mm-dd hh:mm:ss'],
      [5, 1, duration],
    ];
  write_('Match History', 2, 11, active, fmt);
  write_('Splits', 2, 10, splits, [[3, 7, duration]]);
  write_('Segments', 2, 7, segments, [[6, 1, duration]]);
  write_('Timeline', 2, 5, timeline, []);
  write_('Exclusions', 2, 8, excluded, fmt);
  write_('Catch Up', 8, 8, review, fmt);
  SpreadsheetApp.flush();
}
function selections_(rows) {
  const map = new Map(rows.map((r) => [key(r), r]));
  for (const [name, start, width] of [
    ['Catch Up', 8, 8],
    ['Match History', 2, 11],
    ['Exclusions', 2, 8],
  ]) {
    const s = tab(name),
      count = s.getLastRow() - start + 1;
    if (count < 1) continue;
    for (const row of s.getRange(start, 1, count, width).getValues()) {
      const r = map.get(row[width - 1] + ':' + row[0]);
      if (!r) continue;
      if (name === 'Catch Up' && r.state === 'pending') r.decision = row[1];
      if (name === 'Match History' && row[1] === 'Exclude' && r.state === 'active')
        r.state = 'archived';
      if (name === 'Exclusions' && row[1] === 'Restore') {
        if (r.state === 'archived') r.state = 'active';
        else if (r.state === 'excluded') {
          r.state = 'pending';
          r.decision = 'Include';
          r.restored = true;
        }
      }
    }
  }
}
function run_(fn, alreadySaved) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) {
    book().toast('Another import is running. Retry shortly.');
    return;
  }
  try {
    const rows = read_();
    selections_(rows);
    const msg = fn(rows);
    if (!alreadySaved) {
      save_(rows);
      render_(rows);
    }
    dash('C7').setValue(msg);
    book().toast(msg, 'Private Rooms', 8);
  } catch (e) {
    dash('C7').setValue('Stopped. ' + e.message);
    book().toast(e.message, 'Private Rooms', 12);
    throw e;
  } finally {
    lock.releaseLock();
  }
}
function refreshViews() {
  run_(() => 'Views refreshed.');
}
function onEdit(e) {
  const s = e.range.getSheet().getName();
  if (s === 'Dashboard' && e.range.getA1Notation() === 'C5')
    dash('C6').setValue('Check on next import');
  if (
    ['Match History', 'Exclusions'].includes(s) &&
    e.range.getColumn() === 2 &&
    e.range.getRow() > 1
  )
    refreshViews();
}

function season_() {
  const season = api_('/matches?sort=newest&count=1')[0]?.season;
  requireOk(Number.isInteger(season) && season > 0, 'Unable to determine the current season.');
  return season;
}
function page_(p, season, count, before) {
  const list = api_(
    '/users/' +
      p.uuid +
      '/matches?type=3&sort=newest&count=' +
      count +
      '&season=' +
      season +
      (before ? '&before=' + before : ''),
  );
  requireOk(
    Array.isArray(list) &&
      list.every(
        (m) =>
          m.type === 3 &&
          m.season === season &&
          Number.isInteger(m.id) &&
          (!before || m.id < before),
      ),
    'Unexpected match list. Retry later.',
  );
  return list;
}
function put_(rows, r) {
  const i = rows.findIndex((x) => key(x) === key(r));
  if (i < 0) rows.push(r);
  else if (rows[i].state === 'cancelled') rows[i] = r;
}
function importLatest() {
  run_((rows) => {
    const p = player_();
    let latest;
    for (let s = season_(); s > 0 && !latest; s--) latest = page_(p, s, 1, 0)[0];
    if (!latest) return 'No private rooms found.';
    const existing = rows.find(
      (r) => r.id === latest.id && r.uuid === p.uuid && r.state !== 'cancelled',
    );
    if (existing)
      return (
        'Latest match ' +
        latest.id +
        ' is ' +
        {
          active: 'already imported',
          pending: 'awaiting review',
          excluded: 'excluded',
          archived: 'excluded',
        }[existing.state] +
        '.'
      );
    const r = record_(api_('/matches/' + latest.id), p, 'active');
    if (!r) return 'No finish for ' + p.name + ' in match ' + latest.id + '. Nothing imported.';
    put_(rows, r);
    return 'Imported match ' + r.id + ' for ' + r.name + '.';
  });
  autoCheck_();
}
function newSearch_(p) {
  const c = tab('Catch Up'),
    mode = c.getRange('B1').getValue(),
    mark = checkpoint_(p.uuid);
  const q = {
    p,
    mode,
    season: season_(),
    before: 0,
    top: 0,
    seen: 0,
    done: false,
    prior: mark?.id || 0,
  };
  if (mode === 'Last N matches') {
    q.n = Number(c.getRange('D1').getValue());
    requireOk(Number.isSafeInteger(q.n) && q.n > 0, 'Enter a positive match count in Catch Up D1.');
  } else if (mode === 'Date range') {
    const dates = ['B2', 'D2'].map((a) => c.getRange(a).getValue());
    requireOk(
      dates.every((d) => d instanceof Date),
      'Enter both dates in Catch Up B2 and D2.',
    );
    [q.start, q.end] = dates.map(dateKey);
    requireOk(q.start <= q.end, 'The start date must come first.');
  } else {
    requireOk(
      mode === 'Since last catch-up' && q.prior,
      'Start with Last N matches or Date range.',
    );
    q.after = q.prior;
  }
  return q;
}
function searchState_() {
  return JSON.parse(props().getProperty('search') || 'null');
}
function persist_(rows, q) {
  save_(rows);
  props().setProperty('search', JSON.stringify(q));
}
function catchUp() {
  run_((rows) => {
    const p = player_(),
      q = searchState_() || newSearch_(p);
    requireOk(
      q.p.uuid === p.uuid,
      'Confirm or cancel the pending search for ' + q.p.name + ' first.',
    );
    const start = Date.now();
    let calls = 0;
    const known = new Set(rows.filter((r) => r.state !== 'cancelled').map(key));
    while (!q.done && calls < 40 && Date.now() - start < 180000) {
      const count = Math.min(100, q.n ? q.n - q.seen : 100);
      const list = page_(p, q.season, count, q.before);
      calls++;
      let processed = 0;
      for (const m of list) {
        if (calls >= 40 || Date.now() - start >= 180000) break;
        const date = dateKey(new Date(m.date * 1000));
        if ((q.after && m.id <= q.after) || (q.start && date < q.start)) {
          q.done = true;
          break;
        }
        if (!q.prior || m.id <= q.prior) q.covered = true;
        if (!q.end || date <= q.end) {
          if (!q.top) q.top = m.id;
          if (!known.has(p.uuid + ':' + m.id)) {
            const r = record_(api_('/matches/' + m.id), p, 'pending');
            calls++;
            if (r) {
              r.decision = 'Include';
              put_(rows, r);
              known.add(key(r));
            }
          }
        } else q.skippedNewer = true;
        q.before = m.id;
        q.seen++;
        processed++;
        if (q.n && q.seen >= q.n) {
          q.done = true;
          break;
        }
        if (processed % 8 === 0) persist_(rows, q);
      }
      if (!q.done && processed === list.length && list.length < count) {
        q.season--;
        q.before = 0;
        if (q.season < 1) q.done = true;
      }
      persist_(rows, q);
    }
    tab('Catch Up').activate();
    tab('Catch Up')
      .getRange('B5')
      .setValue(
        q.done
          ? 'Review complete. Confirm saves your choices. Cancel discards this review.'
          : 'Search paused. Press Catch Up to continue.',
      );
    return q.done
      ? 'Reviewed ' + q.seen + ' matches. Confirm to save, even if no rows appear.'
      : 'Scanned ' + q.seen + ' matches. Click Catch Up again to continue.';
  });
  autoCheck_();
}
function confirmReview() {
  run_((rows) => {
    const q = searchState_();
    requireOk(!q || q.done, 'Click Catch Up to finish the search before confirming.');
    const pending = rows.filter((r) => r.state === 'pending');
    requireOk(q || pending.length, 'No pending review.');
    requireOk(
      pending.every((r) => ['Include', 'Exclude'].includes(r.decision)),
      'Choose Include or Exclude on each row.',
    );
    for (const r of pending) {
      r.state = r.decision === 'Exclude' ? 'excluded' : 'active';
      delete r.restored;
      delete r.decision;
    }
    save_(rows);
    render_(rows);
    // A narrow manual window must not advance past an unreviewed gap.
    if (q && q.top > q.prior && (!q.prior || q.after || q.covered)) {
      const mark = { id: q.top, label: q.p.name + ' through match ' + q.top };
      props().setProperty('mark' + q.p.uuid, JSON.stringify(mark));
      dash('C6').setValue(mark.label);
    }
    props().deleteProperty('search');
    tab('Catch Up').getRange('B5').setValue('Search saved. Choose a range for a new search.');
    return (
      'Saved ' +
      pending.filter((r) => r.state === 'active').length +
      ' runs. ' +
      pending.filter((r) => r.state === 'excluded').length +
      ' excluded.'
    );
  }, true);
}
function cancelReview() {
  run_((rows) => {
    for (const r of rows)
      if (r.state === 'pending') {
        r.state = r.restored ? 'excluded' : 'cancelled';
        if (!r.restored) r.timeline = [];
        delete r.restored;
        delete r.decision;
      }
    save_(rows);
    props().deleteProperty('search');
    tab('Catch Up').getRange('B5').setValue('Review cancelled. Choose a range for a new search.');
    return 'Review cancelled. The saved catch-up point is unchanged.';
  });
}
function buttonData_() {
  return [
    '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',
  ];
}

// A fresh installation needs only this file. Never repurpose a populated sheet.
function columns_() {
  return {
    'Match History': [
      'Match ID',
      'Status',
      'Played',
      'Player',
      'Completion',
      'Overworld',
      'Nether',
      'Route',
      'Season',
      'VOD',
      'Player UUID',
    ],
    Splits: [
      'Match ID',
      'Player',
      'Nether entry',
      'Bastion',
      'Fortress',
      'Blind travel',
      'Stronghold',
      'End entry',
      'Completion',
      'Player UUID',
    ],
    Segments: ['Match ID', 'Player', 'Step', 'From', 'To', 'Duration', 'Player UUID'],
    'Catch Up': [
      'Match ID',
      'Decision',
      'Played',
      'Player',
      'Completion',
      'Overworld',
      'Nether',
      'Player UUID',
    ],
    Exclusions: [
      'Match ID',
      'Action',
      'Played',
      'Player',
      'Completion',
      'Overworld',
      'Nether',
      'Player UUID',
    ],
    Timeline: ['Match ID', 'Player UUID', 'Source index', 'Event', 'Time (ms)'],
  };
}
function choices_(range, options) {
  range.setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(options, true)
      .setAllowInvalid(false)
      .build(),
  );
}
function initializeBlank_() {
  const sheets = book().getSheets(),
    d = sheets[0];
  requireOk(
    sheets.length === 1 && d.getLastRow() === 0 && !d.getImages().length,
    'Use a new blank spreadsheet or a complete tracker.',
  );
  d.setName('Dashboard');
  d.setHiddenGridlines(true);
  [24, 210, 245, 410].forEach((w, i) => d.setColumnWidth(i + 1, w));
  d.setRowHeights(1, 19, 30);
  d.setRowHeight(11, 48);
  d.getRange('B2')
    .setValue('MCSR Ranked Private Room Tracker')
    .setFontSize(16)
    .setFontWeight('bold');
  d.getRange('B5:B7').setValues([['Minecraft username'], ['Last catch-up'], ['Status']]);
  d.getRange('C5').setNumberFormat('@').setBackground('#fff4d4');
  d.getRange('C6').setValue('No saved search');
  d.getRange('D11').setValue('Configure the range on Catch Up before searching.');
  d.getRange('B13:C17').setValues([
    ['Using the tracker', ''],
    ['Import Latest', 'Check the newest private match only. Unfinished runs are skipped.'],
    ['Catch Up', 'Select a range, review your runs and press Confirm.'],
    ['Exclude a run', 'Choose Exclude in Match History. Restore it in Exclusions.'],
    ['Split times', 'Splits shows elapsed times. Segments follows the actual route.'],
  ]);
  d.getRange('B13:D13').setBackground('#edf0f2').setFontWeight('bold');
  const options = {
    'Match History': ['Included', 'Exclude'],
    'Catch Up': ['Include', 'Exclude'],
    Exclusions: ['Excluded', 'Restore'],
  };
  for (const [name, fields] of Object.entries(columns_())) {
    const s = book().insertSheet(name),
      row = name === 'Catch Up' ? 7 : 1;
    s.setFrozenRows(row);
    s.setColumnWidths(1, fields.length, 180);
    s.setColumnWidth(fields.indexOf('Player UUID') + 1, 300);
    s.getRange(row, 1, 1, fields.length)
      .setValues([fields])
      .setBackground('#edf0f2')
      .setFontWeight('bold');
    if (options[name]) choices_(s.getRange(row + 1, 2, 101 - row, 1), options[name]);
  }
  const c = tab('Catch Up');
  c.setColumnWidth(2, 205);
  c.getRange('A1:D2').setValues([
    ['Search range', 'Last N matches', 'Match count', 25],
    ['Start date', '', 'End date', ''],
  ]);
  choices_(c.getRange('B1'), ['Last N matches', 'Date range', 'Since last catch-up']);
  for (const col of ['B', 'D']) {
    c.getRange(col + '1:' + col + '2').setBackground('#fff4d4');
    c.getRange(col + '2').setNumberFormat('yyyy-mm-dd');
  }
  c.getRange('A4').setValue('Review matches');
  c.getRange('B4').setValue('Choose Include or Exclude for each run. Confirm to save.');
  c.setRowHeight(6, 48);
  d.activate();
}

// Release metadata is data only. Never download or execute remote script code.
function versionParts_(v) {
  requireOk(
    typeof v === 'string' && /^(0|[1-9]\d{0,5})\.(0|[1-9]\d{0,5})\.(0|[1-9]\d{0,5})$/.test(v),
    'Invalid release version.',
  );
  return v.split('.').map(Number);
}
function compareVersions_(a, b) {
  const x = versionParts_(a),
    y = versionParts_(b);
  return x[0] - y[0] || x[1] - y[1] || x[2] - y[2];
}
function latestRelease_() {
  const resp = UrlFetchApp.fetch(RAW + 'main/version.json', {
    muteHttpExceptions: true,
    followRedirects: false,
  });
  requireOk(resp.getResponseCode() === 200, 'Release information unavailable. Try again later.');
  const text = resp.getContentText();
  requireOk(text.length < 8192, 'Unexpected release response.');
  const info = JSON.parse(text);
  requireOk(
    info.project === REPOSITORY && typeof info.notes === 'string' && info.notes.length <= 500,
    'Unrecognized release information.',
  );
  const diff = compareVersions_(info.version, VERSION);
  return {
    version: info.version,
    notes: info.notes,
    newer: diff > 0,
    status:
      diff > 0 ? 'Update available' : diff === 0 ? 'Up to date' : 'Installed version is newer',
    source: PROJECT + '/blob/v' + info.version + '/Tracker.gs',
  };
}
function updateSheet_() {
  let s = tab('Updates');
  if (!s) s = book().insertSheet('Updates');
  const heading = s.getRange('B2').getValue();
  requireOk(
    !s.getLastRow() || heading === 'Tracker updates' || heading === 'GitHub updates',
    'An unrelated tab is named Updates. Rename that tab first.',
  );
  if (heading !== 'GitHub updates') {
    // Upgrade only the known v1.0 instructions area. Never touch saved runs.
    s.getRange('B2:C26').clearContent();
    s.setHiddenGridlines(true);
    s.setColumnWidth(1, 24);
    s.setColumnWidth(2, 220);
    s.setColumnWidth(3, 650);
    s.setRowHeights(2, 23, 42);
    s.getRange('B2:C24').setWrap(true).setVerticalAlignment('middle');
    s.getRange('B2:C2').setBackground('#edf0f2').setFontWeight('bold');
    s.getRange('B2').setValue('GitHub updates');
    s.getRange('B5:B11').setValues([
      ['Installed version'],
      ['Automatic checks'],
      ['Published version'],
      ['Status'],
      ['Checked at'],
      ['Release notes'],
      ['Release source'],
    ]);
    s.getRange('C6').setValue('Off').setBackground('#fff4d4');
    choices_(s.getRange('C6'), ['Off', 'On']);
    s.getRange('B13:C18').setValues([
      ['Check manually', 'Choose Private Rooms → Check for updates.'],
      [
        'Automatic checks',
        'Turn C6 On to check GitHub after imports, at most once per day. No player data is sent to GitHub.',
      ],
      ['1. Back up', 'Finish or cancel Catch Up. Use File → Make a copy before upgrading.'],
      [
        '2. Review',
        'Read the release notes. Open the release source above and copy the entire file.',
      ],
      [
        '3. Install',
        'In Extensions → Apps Script, replace Code.gs, save and run setupTracker. Reload the sheet.',
      ],
      [
        '4. Verify',
        'Confirm the installed version, username, history and exclusions. Keep your backup until verified.',
      ],
    ]);
    s.setRowHeight(10, 110);
  }
  if (s.getRange('C5').getDisplayValue() !== VERSION) {
    s.getRange('C5').setNumberFormat('@').setValue(VERSION);
    s.getRange('C7:C11').clearContent();
    s.getRange('C8').setValue('Check for updates from the Private Rooms menu.');
  }
  return s;
}
function updateSettings() {
  updateSheet_().activate();
}
function checkForUpdates() {
  checkRelease_(true);
}
function checkRelease_(manual) {
  const s = updateSheet_();
  if (manual) s.activate();
  try {
    const r = latestRelease_();
    s.getRange('C7').setNumberFormat('@');
    s.getRange('C7:C11').setValues([
      [r.version],
      [r.status],
      [new Date()],
      ['Release notes: ' + r.notes],
      [r.source],
    ]);
    s.getRange('C9').setNumberFormat('yyyy-mm-dd hh:mm');
    if (manual || r.newer) book().toast(r.status + ' · ' + r.version, 'Private Rooms', 8);
  } catch (e) {
    s.getRange('C7:C11').clearContent();
    s.getRange('C8').setValue('Check failed. Retry from the Private Rooms menu.');
    if (manual) book().toast('Could not check GitHub. Your runs are unchanged.');
  }
}
function autoCheck_() {
  try {
    const s = tab('Updates');
    if (
      !s ||
      s.getRange('B2').getValue() !== 'GitHub updates' ||
      s.getRange('C6').getValue() !== 'On'
    )
      return;
    const now = Date.now();
    if (now - Number(props().getProperty('releaseAttempt') || 0) < dayMs) return;
    props().setProperty('releaseAttempt', String(now));
    checkRelease_(false);
  } catch (e) {
    console.warn('Optional version check skipped.');
  }
}

function statisticsModel_() {
  const data = [
    [
      'Key',
      'Played',
      'Finish',
      'Overworld',
      'Bastion',
      'Nether',
      'Bastion entry',
      'Fortress entry',
      'Blind travel',
      'Stronghold',
      'End entry',
      'Completion',
      'Route',
      'Overworld',
      'Nether',
      'Bastion',
      'Fortress',
      'Blind',
      'Stronghold',
      'End',
      'Fortress + Blind',
      'Eligible',
      'Played',
      'Minutes',
      'Bastion duration',
      'Overworld',
      'Minutes',
      'Bastion',
      'Minutes',
      'Split',
      'Minutes',
      'Share',
      'Overworld groups',
      'Bastion groups',
      'History label',
      'History minutes',
    ],
    [
      "=ARRAYFORMULA(IF(('Match History'!A2:A<>\"\")*('Match History'!B2:B=\"Included\")*('Match History'!E2:E>0),'Match History'!A2:A&\"|\"&'Match History'!K2:K,\"\"))",
      '=ARRAYFORMULA(IF(A2:A="","",\'Match History\'!C2:C*1))',
      '=ARRAYFORMULA(IF(A2:A="","",\'Match History\'!E2:E*1))',
      '=ARRAYFORMULA(IF(A2:A="","",IF(SUBSTITUTE(TRIM(\'Match History\'!F2:F),"-","")="","Custom",PROPER(SUBSTITUTE(TRIM(\'Match History\'!F2:F),"_"," ")))))',
      '=ARRAYFORMULA(IF(A2:A="","",IF(SUBSTITUTE(TRIM(\'Match History\'!G2:G),"-","")="","Custom",PROPER(SUBSTITUTE(TRIM(\'Match History\'!G2:G),"_"," ")))))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!C2:C},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!D2:D},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!E2:E},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!F2:F},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!G2:G},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!H2:H},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IFNA(VLOOKUP(A2:A,{Splits!A2:A&"|"&Splits!J2:J,Splits!I2:I},2,FALSE),"")))',
      '=ARRAYFORMULA(IF(A2:A="","",IF((F2:F>0)*(G2:G>F2:F)*(H2:H>F2:F)*(G2:G<>H2:H)*(I2:I>G2:G)*(I2:I>H2:H)*(J2:J>I2:I)*(K2:K>J2:J)*(L2:L>K2:K)*(ABS(N(L2:L)-C2:C)<0.000000005)*((LEN(F2:F)>0)*ISNONTEXT(F2:F))*((LEN(G2:G)>0)*ISNONTEXT(G2:G))*((LEN(H2:H)>0)*ISNONTEXT(H2:H))*((LEN(I2:I)>0)*ISNONTEXT(I2:I))*((LEN(J2:J)>0)*ISNONTEXT(J2:J))*((LEN(K2:K)>0)*ISNONTEXT(K2:K))*((LEN(L2:L)>0)*ISNONTEXT(L2:L)),IF(G2:G<H2:H,"Bastion first","Fortress first"),"Incomplete")))',
      '=ARRAYFORMULA(IF(V2:V=1,F2:F,""))',
      '=ARRAYFORMULA(IF(V2:V=1,IF(G2:G<H2:H,G2:G,H2:H)-F2:F,""))',
      '=ARRAYFORMULA(IF(V2:V=1,IF(G2:G<H2:H,H2:H,I2:I)-G2:G,""))',
      '=ARRAYFORMULA(IF(V2:V=1,IF(H2:H<G2:G,G2:G,I2:I)-H2:H,""))',
      '=ARRAYFORMULA(IF(V2:V=1,J2:J-I2:I,""))',
      '=ARRAYFORMULA(IF(V2:V=1,K2:K-J2:J,""))',
      '=ARRAYFORMULA(IF(V2:V=1,L2:L-K2:K,""))',
      '=ARRAYFORMULA(IF(M2:M="Bastion first",J2:J-H2:H,""))',
      '=ARRAYFORMULA(IF(A2:A="","",IF(M2:M="Bastion first",1,IF((M2:M="Fortress first")*(Statistics!C58=FALSE),1,0))))',
      '=IF(COUNT(C2:C)=0,"",SORT(FILTER({B2:B,C2:C*1440},A2:A<>""),1,TRUE))',
      null,
      '=ARRAYFORMULA(IF((A2:A<>"")*(G2:G>0)*(H2:H>G2:G)*ISNONTEXT(G2:G)*ISNONTEXT(H2:H),H2:H-G2:G,""))',
      '=IF(Statistics!B6=0,"",FILTER({Statistics!B25:B36,Statistics!D25:D36*1440},Statistics!B25:B36<>""))',
      null,
      '=IF(SUM(Statistics!C42:C53)=0,"",FILTER({Statistics!B42:B53,IF(Statistics!C42:C53>0,Statistics!D42:D53*1440,0)},Statistics!C42:C53>0))',
      null,
      '=IF(Statistics!E58=0,"",FILTER({Statistics!B61:B67,Statistics!C61:C67*1440,Statistics!D61:D67},Statistics!B61:B67<>""))',
      null,
      null,
      '=IF(COUNT(C2:C)=0,"",SORT(UNIQUE(FILTER(D2:D,A2:A<>""))))',
      '=IF(COUNT(C2:C)=0,"",SORT(UNIQUE(FILTER(E2:E,A2:A<>""))))',
      '=IF(COUNT(C2:C)=0,"",FILTER({TEXT(W2:W,"mmm d, hh:mm:ss"),X2:X},W2:W<>""))',
      null,
    ],
  ];
  const page = Array.from({ length: 95 }, () => Array(20).fill(''));
  const set = (row, col, ...items) => items.forEach((v, i) => (page[row - 1][col - 1 + i] = v));
  const d = "'Stats Data'!",
    range = (c) => d + c + '2:' + c,
    finish = range('C'),
    bastion = range('Y');
  set(2, 2, 'Private room statistics');
  set(2, 9, 'MCSR Ranked');
  set(3, 2, 'Included completions only. Times show minutes, seconds and milliseconds.');
  ['Completions', 'Average finish', 'Fastest finish', 'Slowest finish'].forEach((label, i) => {
    const col = [2, 5, 9, 12][i];
    set(5, col, label);
    set(
      6,
      col,
      i === 0
        ? '=COUNT(' + finish + ')'
        : '=IF(B6=0,"-",' + ['', 'AVERAGE', 'MIN', 'MAX'][i] + '(' + finish + '))',
    );
  });
  for (const [start, kind, category, group, metric] of [
    [24, 'Overworld', 'D', 'AG', finish],
    [41, 'Bastion', 'E', 'AH', bastion],
  ]) {
    set(start - 1, 2, kind + ' performance');
    set(start, 2, kind, 'Runs', 'Average', 'Fastest', 'Slowest');
    for (let i = 0; i < 12; i++) {
      const row = start + 1 + i,
        ref = d + group + (i + 2),
        criteria = range(category) + ',B' + row + ',' + metric + ',">0"';
      set(
        row,
        2,
        '=IF(' + ref + '="","",' + ref + ')',
        '=IF(B' + row + '="","",COUNTIFS(' + criteria + '))',
        ...['AVERAGEIFS', 'MINIFS', 'MAXIFS'].map(
          (fn) =>
            '=IF(B' +
            row +
            '="","",IF(C' +
            row +
            '=0,"-",' +
            fn +
            '(' +
            metric +
            ',' +
            criteria +
            ')))',
        ),
      );
    }
  }
  set(54, 2, 'Bastion entry to Fortress entry. Only runs with both events in that order count.');
  set(57, 2, 'Average splits');
  set(58, 2, 'Fortress + Blind', false, 'Eligible runs', '=SUM(' + range('V') + ')');
  set(
    59,
    2,
    '=IF(E58=0,"No eligible runs. All seven milestones are required.",IF(C58,"Bastion-first runs only","Both routes with all seven milestones"))',
  );
  set(60, 2, 'Split', 'Average', 'Share of whole run');
  const names = ['Overworld', 'Nether', 'Bastion', 'Fortress', 'Blind', 'Stronghold', 'End'];
  const combined = ['Overworld', 'Nether', 'Bastion', 'Fortress + Blind', 'Stronghold', 'End', ''];
  for (let i = 0; i < 7; i++) {
    const r = 61 + i;
    set(
      r,
      2,
      '=IF(C58,"' + combined[i] + '","' + names[i] + '")',
      '=IF(B' +
        r +
        '="","",IF(E58=0,"-",IF(C58,AVERAGE(' +
        range('NOPUSTT'[i]) +
        '),AVERAGE(' +
        range('NOPQRST'[i]) +
        '))))',
      '=IF(B' + r + '="","",IF(E58=0,"-",C' + r + '/$C$69))',
    );
  }
  set(
    69,
    2,
    'Average eligible finish',
    '=IF(E58=0,"-",AVERAGEIF(' + range('V') + ',1,' + finish + '))',
    '=IF(E58=0,"-",SUM(D61:D67))',
  );
  set(71, 2, 'The average finish here covers only runs used for these splits.');
  set(76, 2, 'Average finish by seed pairing');
  set(77, 2, 'Minimum runs', 3, 'Yellow means fewer runs than the minimum.');
  set(77, 16, '=MIN(P80:T91)', '=MAX(P80:T91)');
  set(78, 2, 'Green is faster, red is slower. A dash indicates no qualifying data.');
  set(79, 2, 'Overworld / Bastion');
  for (let j = 0; j < 5; j++) set(79, 3 + j, '=IF(B' + (42 + j) + '="","",B' + (42 + j) + ')');
  for (let r = 80; r <= 91; r++) {
    set(r, 2, '=IF(B' + (r - 55) + '="","",B' + (r - 55) + ')');
    for (let j = 0; j < 5; j++) {
      const col = 'CDEFG'[j],
        args = range('D') + ',$B' + r + ',' + range('E') + ',' + col + '$79';
      set(
        r,
        3 + j,
        '=IF(OR($B' +
          r +
          '="",' +
          col +
          '$79=""),"",IF(COUNTIFS(' +
          args +
          ')=0,"-",AVERAGEIFS(' +
          finish +
          ',' +
          args +
          ')))',
      );
      set(
        r,
        16 + j,
        '=IF(AND(' +
          col +
          r +
          '<>"",' +
          col +
          r +
          '<>"-",COUNTIFS(' +
          args +
          ')>=$C$77),' +
          col +
          r +
          ',"")',
      );
    }
  }
  set(93, 2, 'All seed pairings');
  set(94, 2, 'Overworld', 'Bastion', 'Runs', 'Average', 'Fastest', 'Slowest');
  set(
    95,
    2,
    "=IF(B6=0,\"-\",QUERY({'Stats Data'!D2:D,'Stats Data'!E2:E,'Stats Data'!C2:C},\"select Col1, Col2, count(Col3), avg(Col3), min(Col3), max(Col3) where Col1 is not null and Col3 is not null group by Col1, Col2 order by Col1, Col2 label Col1 '', Col2 '', count(Col3) '', avg(Col3) '', min(Col3) '', max(Col3) ''\",0))",
  );
  return { page, data };
}

function installStatistics_() {
  const s = tab('Statistics'),
    d = tab('Stats Data');
  if (s || d) {
    requireOk(
      s &&
        d &&
        s.getRange('B2').getValue() === 'Private room statistics' &&
        d.getRange('A1').getValue() === 'Key',
      'Statistics or Stats Data belongs to another layout. Rename the conflicting tabs first.',
    );
    if (
      s.getRange('D60').getValue() === 'Share of whole run' &&
      d.getRange('Y1').getValue() === 'Bastion duration'
    )
      return;
    throw new Error(
      'Back up the old statistics tabs and rename them before installing this layout.',
    );
  }
  const page = book().insertSheet('Statistics', 1),
    data = book().insertSheet('Stats Data');
  const model = statisticsModel_();
  if (data.getMaxColumns() < 36)
    data.insertColumnsAfter(data.getMaxColumns(), 36 - data.getMaxColumns());
  capacity_(data, 5000);
  page.setHiddenGridlines(true);
  [22, 180, 127, 159, 108, 108, 108, 20, 108, 108, 108, 108, 108].forEach((w, i) =>
    page.setColumnWidth(i + 1, w),
  );
  page.setRowHeights(1, 170, 25);
  page.getRange('C58').insertCheckboxes();
  page
    .getRange('C77')
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireFormulaSatisfied('=AND(ISNONTEXT(C77),C77>=1,C77=INT(C77))')
        .setAllowInvalid(false)
        .build(),
    );
  page.getRange(1, 1, 95, 20).setValues(model.page);
  data.getRange(1, 1, 2, 36).setValues(model.data.map((row) => row.map((v) => v ?? '')));
  for (const n of [2, 6, 23, 40, 57, 76, 93]) {
    page.setRowHeight(n, 36);
    page
      .getRange(n, 2, 1, n === 6 ? 12 : 6)
      .setFontWeight('bold')
      .setFontSize(n === 2 ? 16 : 12)
      .setBackground('#e6f2ef');
  }
  for (const n of [5, 24, 41, 60, 79, 94])
    page
      .getRange(n, 2, 1, n === 5 ? 12 : 6)
      .setFontWeight('bold')
      .setBackground('#edf0f2');
  for (const addr of ['E6', 'I6', 'L6', 'D25:F36', 'D42:F53', 'C61:C69', 'C80:G91', 'E95:G500'])
    page.getRange(addr).setNumberFormat('[mm]:ss.000');
  page.getRange('D61:D69').setNumberFormat('0.0%');
  for (const addr of ['C58', 'C77']) page.getRange(addr).setBackground('#fff2c5');
  for (const col of [27, 29, 31, 36]) data.getRange(2, col, 4999, 1).setNumberFormat('0.00');
  page.hideColumns(16, 5);
  const rule = (formula, color) =>
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(formula)
      .setBackground(color)
      .setRanges([page.getRange('C80:G91')])
      .build();
  const rules = [rule('=AND(C80<>"",C80<>"-",P80="")', '#ffe35c')];
  ['#abe0c3', '#d5edda', '#fff1b9', '#ffdbbb', '#f7b9b8'].forEach((color, i) => {
    const max = i === 4 ? 'P80<=$Q$77' : 'P80<$P$77+($Q$77-$P$77)*' + (i + 1) + '/5';
    rules.push(
      rule('=AND(P80<>"",$Q$77>$P$77,P80>=$P$77+($Q$77-$P$77)*' + i + '/5,' + max + ')', color),
    );
  });
  page.setConditionalFormatRules(rules);
  SpreadsheetApp.flush();
  for (const [kind, title, r, c, len, height] of [
    ['LINE', 'Completion history in minutes', 8, 35, 5000, 320],
    ['BAR', 'Average minutes by Overworld', 23, 26, 13, 360],
    ['BAR', 'Bastion entry to Fortress entry in minutes', 40, 28, 13, 340],
    ['BAR', 'Average split duration in minutes', 57, 30, 8, 385],
    ['PIE', 'Share of average completion time', 76, 30, 8, 380],
  ]) {
    const pie = kind === 'PIE';
    const chart = page
      .newChart()
      .setChartType(Charts.ChartType[kind])
      .setPosition(r, r === 8 ? 2 : 9, 0, 0)
      .setOption('title', title)
      .setOption('width', r === 8 ? 1310 : 532)
      .setOption('height', height)
      .setOption('legend', { position: pie ? 'right' : 'none' })
      .setNumHeaders(pie ? 0 : 1);
    if (pie)
      chart
        .addRange(data.getRange('AD2:AD8'))
        .addRange(data.getRange('AF2:AF8'))
        .setOption('pieHole', 0.54);
    else
      chart
        .addRange(data.getRange(1, c, len, 2))
        .setOption('colors', ['#177366'])
        .setOption('pointSize', 5);
    page.insertChart(chart.build());
  }
  data.hideSheet();
  tab('Dashboard').activate();
}
