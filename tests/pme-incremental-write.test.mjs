// PME（35 - PME计算.js）— 增量删行筛选防护、行数断言与存量去重回归测试
// 运行：node --test tests/pme-incremental-write.test.mjs
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

const code = fs.readFileSync(new URL('../35 - PME计算.js', import.meta.url), 'utf8');
(0, eval)(code);

const HEADERS = [
  '序列号/ Serial No.',
  '工序/ KeyProcess',
  '保养日期/ PM_Date',
  '机台号/ Workcenter',
  'Production_AvailableTime_BEFORE PM',
  'Production_AvailableTime_AFTER PM',
  'AU_BEFORE PM',
  'AU_AFTER PM',
  'UPDT_BEFORE PM',
  'UPDT_AFTER PM',
  'UPDT Gap',
  '保养月份/ YearMonth',
  '子工序/ SubProcess',
  '生产状态/ Production Status',
  '绩效状态/ Performance Status',
  '根本原因/  Root cause',
  '预防措施/Preventive action',
  '状态/Status',
  '豁免与否/ Exempt?',
  '豁免原因/ Exemption Reason',
  '周次/ WeekNum',
];

function makeRow(serial, pmDate, workcenter, afterHours, overrides = {}) {
  const row = [
    serial,
    overrides.keyProcess || 'TF',
    pmDate,
    workcenter,
    overrides.beforeHours ?? 148,
    afterHours,
    overrides.auBefore || '80.00%',
    overrides.auAfter || '81.00%',
    overrides.updtBefore || '15.00%',
    overrides.updtAfter || '14.00%',
    overrides.updtGap ?? -0.01,
    overrides.yearMonth || '202612',
    overrides.subProcess || 'AFT & USW',
    overrides.productionStatus || (afterHours >= 144 ? '生产' : '未达144'),
    overrides.performanceStatus || (afterHours >= 144 ? '好/Good' : ''),
    overrides.rootCause || '',
    overrides.preventiveAction || '',
    overrides.status || '',
    overrides.exempt ?? false,
    overrides.exemptReason || '',
    overrides.weekNum || '2026-W51',
  ];
  return row;
}

function installMockSpreadsheetApp(events) {
  const original = globalThis.SpreadsheetApp;
  globalThis.SpreadsheetApp = {
    flush: () => events.push({ op: 'flush' }),
    newDataValidation: () => ({
      requireCheckbox: () => ({
        build: () => ({ type: 'CHECKBOX' }),
      }),
    }),
  };
  return () => {
    globalThis.SpreadsheetApp = original;
  };
}

function makeMockSheet(initialRows, { hasFilter = false, ignoreDelete = false } = {}) {
  const data = initialRows.map((row) => row.slice());
  const events = [];
  let filterActive = hasFilter;

  const sheet = {
    events,
    data,
    getLastRow: () => data.length,
    getMaxRows: () => data.length + 10,
    getMaxColumns: () => HEADERS.length,
    insertRowsAfter: () => {},
    insertColumnsAfter: () => {},
    getFilter: () => {
      if (!filterActive) return null;
      return {
        remove: () => {
          events.push({ op: 'filter.remove' });
          filterActive = false;
        },
      };
    },
    deleteRows: (startRow, numRows) => {
      events.push({ op: 'deleteRows', startRow, numRows });
      if (!ignoreDelete) {
        data.splice(startRow - 1, numRows);
      }
    },
    getRange: (startRow, startCol, numRows, numCols) => ({
      setValues: (values) => {
        events.push({ op: 'setValues', startRow, startCol, numRows, numCols, values: values.map((r) => r.slice()) });
        for (let i = 0; i < numRows; i++) {
          const targetIdx = startRow - 1 + i;
          while (data.length <= targetIdx) data.push(new Array(HEADERS.length).fill(''));
          for (let j = 0; j < numCols; j++) {
            data[targetIdx][startCol - 1 + j] = values[i][j];
          }
        }
      },
      setNumberFormat: () => {},
      setDataValidation: () => {},
      clearDataValidations: () => {},
    }),
  };
  return sheet;
}

test('删行前移除活动基础筛选器，并在正确位移行号上更新后续记录', () => {
  const existingRows = [
    HEADERS.slice(),
    makeRow('2026-07-16T1AFT302', '2026-07-16', 'T1AFT302', 148, { yearMonth: '202607', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA', weekNum: '2026-W29' }),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 131),
    makeRow('2026-12-16H1FCS012', '2026-12-16', 'H1FCS012', 150, { keyProcess: 'IM', subProcess: 'IM', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA' }),
  ];
  const mergedRows = [
    HEADERS.slice(),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 150, { productionStatus: '生产', performanceStatus: '差/Bad', exempt: 'NA', exemptReason: 'NA' }),
    makeRow('2026-12-16H1FCS012', '2026-12-16', 'H1FCS012', 150, { keyProcess: 'IM', subProcess: 'IM', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA' }),
  ];

  const sheet = makeMockSheet(existingRows, { hasFilter: true, ignoreDelete: false });
  const restore = installMockSpreadsheetApp(sheet.events);
  try {
    const stats = _pme_writeMasterDataIncremental(sheet, existingRows, mergedRows);
    assert.deepEqual(stats, { deletedCount: 1, updatedCount: 1, addedCount: 0 });
  } finally {
    restore();
  }

  const filterIdx = sheet.events.findIndex((e) => e.op === 'filter.remove');
  const deleteIdx = sheet.events.findIndex((e) => e.op === 'deleteRows');
  assert.ok(filterIdx !== -1, '应调用 filter.remove()');
  assert.ok(deleteIdx !== -1, '应调用 deleteRows');
  assert.ok(filterIdx < deleteIdx, 'filter.remove() 必须在 deleteRows 之前执行');

  const serials = sheet.data.slice(1).map((r) => r[0]);
  assert.deepEqual(serials, ['2026-12-16T1AFT308', '2026-12-16H1FCS012']);
  assert.equal(sheet.data[1][5], 150, 'T1AFT308 应在位移后的第 2 行更新为 150');
  assert.equal(sheet.data[2][0], '2026-12-16H1FCS012', 'H1FCS012 不应被错位覆盖');
});

test('deleteRows 静默未生效时触发行数断言中止，不执行任何后续 setValues 写入', () => {
  const existingRows = [
    HEADERS.slice(),
    makeRow('2026-07-16T1AFT302', '2026-07-16', 'T1AFT302', 148, { yearMonth: '202607', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA', weekNum: '2026-W29' }),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 131),
    makeRow('2026-12-16H1FCS012', '2026-12-16', 'H1FCS012', 150, { keyProcess: 'IM', subProcess: 'IM', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA' }),
  ];
  const mergedRows = [
    HEADERS.slice(),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 150, { productionStatus: '生产', performanceStatus: '差/Bad', exempt: 'NA', exemptReason: 'NA' }),
    makeRow('2026-12-16H1FCS012', '2026-12-16', 'H1FCS012', 150, { keyProcess: 'IM', subProcess: 'IM', productionStatus: '生产', performanceStatus: '好/Good', exempt: 'NA', exemptReason: 'NA' }),
  ];

  const sheet = makeMockSheet(existingRows, { hasFilter: false, ignoreDelete: true });
  const restore = installMockSpreadsheetApp(sheet.events);
  try {
    assert.throws(
      () => _pme_writeMasterDataIncremental(sheet, existingRows, mergedRows),
      /Master Data 增量删行校验失败：预期删除 1 行，实际减少 0 行，已中止写入以防行号错位/
    );
  } finally {
    restore();
  }

  const writeEvents = sheet.events.filter((e) => e.op === 'setValues');
  assert.equal(writeEvents.length, 0, '删行校验失败后不得执行任何 setValues 写入');
});

test('incremental 模式对存量重复序列号去重，合并人工列并记录告警及待删行号', () => {
  const existingRows = [
    HEADERS.slice(),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 150, {
      productionStatus: '生产',
      performanceStatus: '差/Bad',
      exempt: 'NA',
      exemptReason: 'NA',
    }),
    makeRow('2026-12-16T1AFT308', '2026-12-16', 'T1AFT308', 131, {
      rootCause: '气缸泄漏',
      preventiveAction: '更换密封圈',
      status: '进行中',
    }),
    makeRow('2026-12-16H1FCS012', '2026-12-16', 'H1FCS012', 150, {
      keyProcess: 'IM',
      subProcess: 'IM',
      productionStatus: '生产',
      performanceStatus: '好/Good',
      exempt: 'NA',
      exemptReason: 'NA',
    }),
  ];

  const warnings = [];
  const pmPlans = [
    { pmDate: '2026-12-16', workcenter: 'T1AFT308', serialNo: '2026-12-16T1AFT308' },
    { pmDate: '2026-12-16', workcenter: 'H1FCS012', serialNo: '2026-12-16H1FCS012' },
  ];

  const mergedRows = _pme_upsertMasterData(
    existingRows,
    [],
    pmPlans,
    2026,
    [],
    [],
    { mode: 'incremental', warnings }
  );

  const matching = mergedRows.slice(1).filter((r) => r[0] === '2026-12-16T1AFT308');
  assert.equal(matching.length, 1, '重复序列号应去重为 1 行');
  assert.equal(matching[0][5], 150, '应保留首行最新数据');
  assert.equal(matching[0][15], '气缸泄漏', '应合并冗余行的根本原因');
  assert.equal(matching[0][16], '更换密封圈', '应合并冗余行的预防措施');
  assert.equal(matching[0][17], '进行中', '应合并冗余行的状态');
  assert.ok(
    warnings.some((w) => w.includes('Master Data 增量去重合并冗余行: 2026-12-16T1AFT308')),
    '应记录去重告警'
  );

  const writePlan = _pme_buildIncrementalMasterDataWritePlan(existingRows, mergedRows);
  assert.deepEqual(writePlan.deleteRows, [3], '第 3 行（重复冗余行）应进入待删除列表');
});
