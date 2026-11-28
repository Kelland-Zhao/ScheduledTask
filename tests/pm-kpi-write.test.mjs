import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const code = fs.readFileSync(new URL('../07 - PM_KPI写入.js', import.meta.url), 'utf8');

function loadContext(extra = {}) {
  const ctx = vm.createContext({
    console,
    Date,
    ...extra,
  });
  vm.runInContext(code, ctx);
  return ctx;
}

function makeSheetHeaderAndOct() {
  return [
    ['', '', '', ''],
    ['', '', '', ''],
    ['Month', 'Process', 'Total PM Count', 'UPDT Reduction Valid Count'],
    [202610, 'AFT', 19, 9],
    [202610, 'HSL+BOU', 12, 7],
    [202610, 'ZAH', 12, 7],
    [202610, 'TF', 43, 23],
    [202610, 'PK', 4, 3],
    [202610, 'IM', 10, 5],
    ['', '', '', ''],
    ['', '', '', ''],
  ];
}

test('3.PM_KPI 缺少当月骨架行时，自动按固定6工序顺序补齐并写入 C/D', () => {
  const ctx = loadContext();
  const abcd = makeSheetHeaderAndOct();
  const groups = {
    '202610': { IM: { total: 10, valid: 5 }, AFT: { total: 19, valid: 9 } },
    '202611': {
      AFT: { total: 37, valid: 15 },
      'HSL+BOU': { total: 19, valid: 11 },
      ZAH: { total: 17, valid: 7 },
      TF: { total: 73, valid: 33 },
      PK: { total: 5, valid: 3 },
      IM: { total: 19, valid: 10 },
    },
    '202612': { IM: { total: 1, valid: 1 } }, // 未来月份不得提前建行
  };

  const plan = ctx._pmKpi_planUpdates(abcd, groups, '202611');
  assert.equal(plan.startAppendRow, 10);
  assert.deepEqual(Array.from(plan.rowsToAppend, (r) => Array.from(r)), [
    [202611, 'AFT'],
    [202611, 'HSL+BOU'],
    [202611, 'ZAH'],
    [202611, 'TF'],
    [202611, 'PK'],
    [202611, 'IM'],
  ]);
  assert.equal(plan.updates.length, 6);
  const imUpd = Array.from(plan.updates).find((u) => u.key === '202611_IM');
  assert.deepEqual(
    { row: imUpd.row, total: imUpd.total, valid: imUpd.valid, isRefresh: imUpd.isRefresh },
    { row: 15, total: 19, valid: 10, isRefresh: false }
  );
});

test('当前自然月数据变化时允许刷新 C/D；历史月已有值即使变化也保持幂等跳过', () => {
  const ctx = loadContext();
  const abcd = [
    ...makeSheetHeaderAndOct().slice(0, 9),
    [202611, 'AFT', 30, 12],
    [202611, 'HSL+BOU', 19, 11],
    [202611, 'ZAH', 17, 7],
    [202611, 'TF', 66, 30],
    [202611, 'PK', 5, 3],
    [202611, 'IM', 17, 9],
  ];
  const groups = {
    '202610': { IM: { total: 99, valid: 99 } }, // 历史月变动应跳过
    '202611': {
      AFT: { total: 37, valid: 15 },
      'HSL+BOU': { total: 19, valid: 11 }, // 未变化，不应重复写
      ZAH: { total: 17, valid: 7 },
      TF: { total: 73, valid: 33 },
      PK: { total: 5, valid: 3 },
      IM: { total: 19, valid: 10 },
    },
  };

  const plan = ctx._pmKpi_planUpdates(abcd, groups, '202611');
  assert.equal(plan.rowsToAppend.length, 0);
  const keys = Array.from(plan.updates, (u) => u.key);
  assert.deepEqual(keys, ['202611_AFT', '202611_TF', '202611_IM']);
  for (const u of plan.updates) {
    assert.equal(u.isRefresh, true);
  }
});

test('writePMKPI 端到端 mock：自动补行写入并写成功日志，重复执行幂等跳过', () => {
  const grid = makeSheetHeaderAndOct().map((r) => r.slice());
  const logs = [];

  const mockKpiSheet = {
    getMaxRows: () => grid.length,
    insertRowsAfter: (_after, count) => {
      for (let i = 0; i < count; i++) grid.push(['', '', '', '']);
    },
    getRange: (a, b, c, d) => {
      if (a === 'A:D') {
        return { getValues: () => grid.map((r) => r.slice(0, 4)) };
      }
      return {
        setValues: (vals) => {
          for (let r = 0; r < c; r++) {
            for (let col = 0; col < d; col++) {
              grid[a - 1 + r][b - 1 + col] = vals[r][col];
            }
          }
        },
      };
    },
  };

  const masterRows = [
    ['Seq', 'Key', 'Date', 'WC', '', '', '', '', '', '', '', 'YM', 'Sub', 'Prod', 'Perf'],
    [1, 'IM', '2026-11-01', 'H1HTA656', '', '', '', '', '', '', '', '202611', 'IM', '生产', '好/Good'],
    [2, 'IM', '2026-11-02', 'H1HTA657', '', '', '', '', '', '', '', '202611', 'IM', '生产', '差/Bad'],
    [3, 'IM', '2026-11-03', 'H2FCS505', '', '', '', '', '', '', '', '202611', 'IM', '生产', '好/Good'], // 排除
    [4, 'IM', '2026-11-04', 'H1HTA765', '', '', '', '', '', '', '', '202611', 'IM', '未达144', ''], // 非生产
    [5, 'PK', '2026-11-05', 'PK01', '', '', '', '', '', '', '', '202611', 'PK', '生产', '好/Good'],
  ];

  const srcSS = {
    getSheetByName: (name) => {
      if (name === 'KPI排除条件') {
        return {
          getDataRange: () => ({
            getValues: () => [
              ['WC', 'h', 'desc', 'status'],
              ['H2FCS505', 8, '非正式', '启用'],
            ],
          }),
        };
      }
      if (name === 'TF Machine Type') {
        return { getDataRange: () => ({ getValues: () => [['WC', '', 'Type']] }) };
      }
      if (name === 'Master Data') {
        return { getDataRange: () => ({ getValues: () => masterRows }) };
      }
      throw new Error('Unexpected sheet ' + name);
    },
  };

  const destSS = {
    getSheetByName: () => mockKpiSheet,
  };

  const ctx = loadContext({
    SpreadsheetApp: {
      openById: (id) => (id === '1C7z16Ww22dfGxeqKRrBw27J-zmXXStAt2xoEYwL-V24' ? srcSS : destSS),
    },
    Utilities: { formatDate: () => '202611' },
    Session: { getScriptTimeZone: () => 'Asia/Shanghai' },
    writeLog: (...args) => logs.push(args),
  });

  // 第一次运行：自动补 6 行，写入 2 行（PK, IM）
  ctx.writePMKPI();
  assert.equal(logs.length, 1);
  assert.equal(logs[0][1], '成功');
  assert.match(logs[0][2], /新增 6 行骨架，写入 2 行/);
  assert.deepEqual(grid[13], [202611, 'PK', 1, 1]);
  assert.deepEqual(grid[14], [202611, 'IM', 2, 1]);

  // 第二次运行：幂等跳过
  ctx.writePMKPI();
  assert.equal(logs.length, 2);
  assert.equal(logs[1][1], '跳过');
});
