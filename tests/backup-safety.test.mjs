import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const shiftSrc = fs.readFileSync(new URL('../16 - 交接班数据备份.js', import.meta.url), 'utf8');
const pmSrc = fs.readFileSync(new URL('../17 - 保养数据备份.js', import.meta.url), 'utf8');
const pcSrc = fs.readFileSync(new URL('../18 - 点检数据备份.js', import.meta.url), 'utf8');

function createMockSheet(rows, { maxRows = 3000, frozenRows = 1, hasFilter = true } = {}) {
  let grid = rows.map(r => r.slice());
  let currentMaxRows = Math.max(maxRows, grid.length);
  let cleared = false;
  let filterRemoved = false;
  let deletedArgs = null;
  let filterObj = hasFilter ? { remove() { filterRemoved = true; filterObj = null; } } : null;

  return {
    _state: () => ({ grid, currentMaxRows, cleared, filterRemoved, deletedArgs }),
    getFilter: () => filterObj,
    getFrozenRows: () => frozenRows,
    getMaxRows: () => currentMaxRows,
    getLastRow: () => grid.length,
    getDataRange: () => ({ getValues: () => grid.map(r => r.slice()) }),
    clearContents() { cleared = true; grid = []; },
    getRange(row, col, numRows, numCols) {
      return {
        setValues(vals) {
          for (let r = 0; r < vals.length; r++) {
            for (let c = 0; c < vals[r].length; c++) {
              if (typeof vals[r][c] === 'string' && vals[r][c].length > 50000) {
                throw new Error('Your input contains more than the maximum of 50000 characters in a single cell.');
              }
            }
            const idx = row - 1 + r;
            while (grid.length <= idx) grid.push([]);
            grid[idx] = vals[r].slice();
          }
        },
      };
    },
    deleteRows(startRow, howMany) {
      if (startRow <= frozenRows || currentMaxRows - howMany <= frozenRows) {
        throw new Error('Sorry, it is not possible to delete all non-frozen rows.');
      }
      deletedArgs = { startRow, howMany };
      currentMaxRows -= howMany;
    },
  };
}

function runBackupScript(source, sourceSheet, fnName) {
  const logs = [];
  const backupSheet = createMockSheet([], { maxRows: 500, hasFilter: false });
  const backupSS = {
    getId: () => 'bk-id',
    getSheetByName: (n) => (n === 'Sheet1' ? null : backupSheet),
    insertSheet: () => backupSheet,
    getSheets: () => [backupSheet],
    deleteSheet: () => {},
  };
  const sandbox = {
    currentTimeZone: 'Asia/Shanghai',
    writeLog: (fn, status, msg) => logs.push({ fn, status, msg }),
    SpreadsheetApp: {
      openById: () => ({ getSheetByName: () => sourceSheet }),
      create: () => backupSS,
    },
    DriveApp: {
      getFolderById: () => ({}),
      getFileById: () => ({ moveTo: () => {} }),
    },
    Utilities: {
      formatDate: () => '2027-01-02 08:50:00',
    },
    Date: class extends Date {
      constructor(...args) {
        if (args.length === 0) super('2027-01-02T00:50:00Z');
        else super(...args);
      }
    },
    console,
  };
  vm.runInNewContext(source, sandbox);
  sandbox[fnName]({});
  return { logs, backupSheet, sandbox };
}

test('backupPMRecords compacts oversized JSON >50000 chars, removes filter, and preserves frozen+1 row', () => {
  const bigTasks = Array.from({ length: 180 }, (_, i) => ({
    'Task No': `HA-${i}`,
    'Task Description': '检查液压接头与密封件是否漏油并紧固确认无异常',
    'Unit': '',
    'Component': '',
    'Logic': '',
    'TagName': '',
    'LL Limited': '',
    'HH Limited': '',
    'valueAndNote': '',
    'Task Status': '',
    'ExtraEmpty1': '',
    'ExtraEmpty2': '',
    'ExtraEmpty3': '',
    'ExtraEmpty4': '',
    'ExtraEmpty5': '',
    'ExtraEmpty6': '',
    'ExtraEmpty7': '',
    'ExtraEmpty8': '',
  }));
  const oversizedJson = JSON.stringify(bigTasks);
  assert.ok(oversizedJson.length > 50000, `Expected >50000, got ${oversizedJson.length}`);

  const header = ['PM No.', 'PmStatus', 'Notif', 'People', 'PlanDate', 'StartDate', 'StartTime', 'EndDate', 'EndTime', 'WC', '任务明细'];
  const row2026Done = ['20260501H1', '已完成', '1', 'A', '2026-05-01', '2026-05-01', '08:00', '2026-05-01', '15:00', 'H1', '[]'];
  const rowKeepBig = ['20260818P2HA6007', '进行中', '2', 'B', '2026-08-18', '2026-08-18', '08:00', '', '', 'P2HA6007', oversizedJson];
  const rowKeep2027 = ['20270102H2HTA360', '人员已分配', '', '范朝锋', '2027-01-02', '', '', '', '', 'H2HTA360', '[]'];

  const ws = createMockSheet([header, row2026Done, rowKeepBig, rowKeep2027], { maxRows: 3000, frozenRows: 1, hasFilter: true });
  const { logs } = runBackupScript(pmSrc, ws, 'backupPMRecords');

  assert.equal(logs.length, 1);
  assert.equal(logs[0].status, '成功');
  assert.match(logs[0].msg, /无损压缩超长单元格 1 处/);

  const st = ws._state();
  assert.equal(st.filterRemoved, true);
  assert.equal(st.grid.length, 3); // header + 2 keep rows
  assert.equal(st.grid[1][0], '20260818P2HA6007');
  assert.ok(st.grid[1][10].length < 50000);
  assert.equal(st.grid[2][0], '20270102H2HTA360');
  assert.equal(st.deletedArgs.startRow, 4);
});

test('backupPMRecords aborts BEFORE clearing sourceSheet if a cell still exceeds 50000 chars', () => {
  const uncompactable = 'X'.repeat(55000);
  const header = ['PM No.', 'PmStatus', 'Notif', 'People', 'PlanDate', 'StartDate', 'StartTime', 'EndDate', 'EndTime', 'WC', '任务明细'];
  const row2026Done = ['20260501H1', '已完成', '1', 'A', '2026-05-01', '2026-05-01', '08:00', '2026-05-01', '15:00', 'H1', '[]'];
  const rowKeepBad = ['20261201BAD', '进行中', '2', 'B', '2026-12-01', '', '', '', '', 'BAD', uncompactable];

  const ws = createMockSheet([header, row2026Done, rowKeepBad], { maxRows: 3000, frozenRows: 1, hasFilter: true });
  const { logs } = runBackupScript(pmSrc, ws, 'backupPMRecords');

  assert.equal(logs[0].status, '异常');
  assert.match(logs[0].msg, /未清空源表/);
  assert.equal(ws._state().cleared, false, 'sourceSheet must NOT be cleared when pre-check fails');
  assert.equal(ws._state().grid.length, 3);
});

test('backupShiftRecords does not throw when keepRows only has header (frozenRows=1)', () => {
  const header = Array.from({ length: 12 }, (_, i) => `C${i}`);
  const row2026 = Array.from({ length: 12 }, (_, i) => (i === 11 ? '2026-12-31' : `v${i}`));
  const ws = createMockSheet([header, row2026], { maxRows: 2000, frozenRows: 1, hasFilter: true });

  const { logs } = runBackupScript(shiftSrc, ws, 'backupShiftRecords');
  assert.equal(logs[0].status, '成功');
  assert.equal(ws._state().filterRemoved, true);
  assert.equal(ws._state().deletedArgs.startRow, 3); // leaves frozen row 1 + row 2 intact
  assert.equal(ws._state().currentMaxRows, 2);
});

test('backupInspectionRecords removes filter and protects frozenRows+1', () => {
  const header = Array.from({ length: 10 }, (_, i) => `C${i}`);
  const row2026 = Array.from({ length: 10 }, (_, i) => (i === 7 ? '2026-12-31' : `v${i}`));
  const ws = createMockSheet([header, row2026], { maxRows: 2000, frozenRows: 1, hasFilter: true });

  const { logs } = runBackupScript(pcSrc, ws, 'backupInspectionRecords');
  assert.equal(logs[0].status, '成功');
  assert.equal(ws._state().filterRemoved, true);
  assert.equal(ws._state().deletedArgs.startRow, 3);
  assert.equal(ws._state().currentMaxRows, 2);
});
