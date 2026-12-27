const fs = require('fs'),
  assert = require('node:assert/strict'),
  vm = require('vm');
const match = require('./fixture.cjs'),
  list = [match];
const db = {},
  props = new Map();
class Sheet {
  constructor() {
    this.values = {};
  }
  getLastRow() {
    return Math.max(0, ...Object.keys(this.values).map((k) => +k.split(',')[0]));
  }
  getMaxRows() {
    return 10000;
  }
  activate() {}
  getRange(row, col, h = 1, w = 1) {
    if (typeof row === 'string') {
      const [a, b = a] = row.split(':');
      col = a.charCodeAt(0) - 64;
      row = +a.slice(1);
      h = +b.slice(1) - row + 1;
      w = b.charCodeAt(0) - 63 - col;
    }
    let at = (i = 0, j = 0) => [row + i, col + j].join(',');
    const getValue = () => this.values[at()] ?? '';
    return {
      getValue,
      getDisplayValue: () => String(getValue()),
      setValue: (v) => (this.values[at()] = v),
      setNumberFormat() {},
      setDataValidation() {},
      clearContent: () => {
        for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) delete this.values[at(i, j)];
      },
      getValues: () =>
        Array.from({ length: h }, (_, i) =>
          Array.from({ length: w }, (_, j) => this.values[at(i, j)] ?? ''),
        ),
      setValues: (v) => {
        assert.equal(v.length, h);
        v.forEach((line, i) => {
          assert.equal(line.length, w);
          line.forEach((x, j) => (this.values[at(i, j)] = x));
        });
      },
    };
  }
}
const sheet = (n) => (db[n] ??= Object.assign(new Sheet(), { values: { '1,1': 'Header' } }));
let ctx = {
  installHarness,
  console,
  fs,
  assert,
  match,
  list,
  Date,
  sheet,
  props,
  SpreadsheetApp: {
    getActiveSpreadsheet: () => ({
      getSpreadsheetTimeZone: () => 'UTC',
      getSheetByName: sheet,
      toast() {},
    }),
    flush() {},
  },
  LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  Utilities: { formatDate: (d) => d.toISOString().slice(0, 10) },
  PropertiesService: {
    getDocumentProperties: () => ({
      getProperty: (k) => props.get(k),
      setProperty: (k, v) => props.set(k, v),
      deleteProperty: (k) => props.delete(k),
    }),
  },
};
vm.runInNewContext(
  fs.readFileSync('Tracker.gs', 'utf8') + '\n' + fs.readFileSync('tests/cases.js', 'utf8'),
  ctx,
);

function installHarness() {
  const chain = {};
  for (const name of [
    'addItem',
    'requireFormulaSatisfied',
    'whenFormulaSatisfied',
    'setBackground',
    'setRanges',
    'setChartType',
    'setOption',
    'setNumHeaders',
    'setPosition',
    'addRange',
    'addSeparator',
    'addToUi',
    'requireValueInList',
    'setAllowInvalid',
    'build',
  ])
    chain[name] = () => chain;
  const sheets = { Blank: new Sheet() };
  const workbook = {
    getSheets: () => Object.values(sheets),
    getSheetByName: (n) => sheets[n],
    insertSheet: (n) => (sheets[n] = new Sheet()),
  };
  ctx.SpreadsheetApp.getActiveSpreadsheet = () => workbook;
  ctx.SpreadsheetApp.getUi = () => ({ createMenu: () => chain });
  ctx.Charts = { ChartType: { BAR: 'BAR', PIE: 'PIE', LINE: 'LINE' } };
  ctx.SpreadsheetApp.newConditionalFormatRule = () => chain;
  Sheet.prototype.newChart = () => chain;
  Sheet.prototype.getMaxColumns = () => 36;
  Sheet.prototype.insertChart = function () {
    this.chartCount = (this.chartCount || 0) + 1;
  };
  ctx.SpreadsheetApp.newDataValidation = () => chain;
  ctx.Utilities.newBlob = ctx.Utilities.base64Decode = (x) => x;
  Sheet.prototype.setName = function (n) {
    delete sheets.Blank;
    sheets[n] = this;
  };
  for (const name of [
    'hideSheet',
    'hideColumns',
    'setConditionalFormatRules',
    'setColumnWidths',
    'setColumnWidth',
    'setRowHeight',
    'setRowHeights',
    'setHiddenGridlines',
    'setFrozenRows',
  ])
    Sheet.prototype[name] = () => {};
  const range = Sheet.prototype.getRange;
  Sheet.prototype.getRange = function (...args) {
    const target = range.apply(this, args);
    for (const name of [
      'setValue',
      'setNumberFormat',
      'setBackground',
      'setFontSize',
      'insertCheckboxes',
      'setFontWeight',
      'setWrap',
      'setVerticalAlignment',
      'setValues',
    ]) {
      const fn = target[name];
      target[name] = (...a) => {
        if (fn) fn(...a);
        return target;
      };
    }
    return target;
  };
  Sheet.prototype.getImages = function () {
    return (this.images ??= []);
  };
  Sheet.prototype.insertImage = function () {
    const img = {
      getAltTextTitle() {
        return this.title;
      },
      setAltTextTitle(t) {
        this.title = t;
        return this;
      },
      assignScript(n) {
        this.action = n;
      },
    };
    this.getImages().push(img);
    return img;
  };
}
