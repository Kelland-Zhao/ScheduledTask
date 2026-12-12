import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const code = fs.readFileSync(new URL('../37 - 周期低下限超期提醒.js', import.meta.url), 'utf8');

function loadContext(extra = {}) {
  const ctx = vm.createContext({
    console,
    Date,
    encodeURIComponent,
    ...extra,
  });
  vm.runInContext(code, ctx);
  return ctx;
}

const QA_HEADERS = [
  '报警编号', '车间', '班次', '日期', '报警时间',
  '产品名称', 'SKU', '机台号', '实际值', '标准值',
  '处置', '跟进人', '是否停机', '冻结原因',
];

const CLOSELOOP_HEADERS = ['AlarmID', 'Status', 'Owner', 'RR', 'RCACategory', 'RejectReason'];

function makeUserRow(name, email = '') {
  const row = new Array(15).fill('');
  row[1] = name;
  row[9] = email;
  return row;
}

test('超期边界判定：3天不超期、4天超期，待审核/已关闭不触发，支持自定义阈值与斜杠日期', () => {
  const ctx = loadContext();

  const eq3 = ctx._cll_computeResponseOverdue_('2026-12-09', '待处理', '2026-12-12', 3);
  assert.equal(eq3.daysSinceAlarm, 3);
  assert.equal(eq3.responseOverdue, false);

  const gt3 = ctx._cll_computeResponseOverdue_('2026-12-08', '', '2026-12-12', 3);
  assert.equal(gt3.status, '待处理');
  assert.equal(gt3.daysSinceAlarm, 4);
  assert.equal(gt3.responseOverdue, true);

  const slashDate = ctx._cll_computeResponseOverdue_('2026/12/4', '待处理', '2026-12-12', 3);
  assert.equal(slashDate.daysSinceAlarm, 8);
  assert.equal(slashDate.responseOverdue, true);

  const customThreshold = ctx._cll_computeResponseOverdue_('2026-12-08', '待处理', '2026-12-12', 5);
  assert.equal(customThreshold.responseOverdue, false);

  const reviewOver10 = ctx._cll_computeResponseOverdue_('2026-12-01', '待审核', '2026-12-12', 3);
  assert.equal(reviewOver10.responseOverdue, false);

  const closedOver10 = ctx._cll_computeResponseOverdue_('2026-12-01', '已关闭', '2026-12-12', 3);
  assert.equal(closedOver10.responseOverdue, false);
});

test('已指派路由与邮箱解析：支持【邮箱】、纯邮箱、纯姓名反查 userID 且抄送审核人', () => {
  const ctx = loadContext();
  const userRows = [
    ['title'],
    ['header'],
    makeUserRow('张长龙', ''),
    makeUserRow('张长龙', 'lyon_zhang@colpal.com'),
    makeUserRow('卢少辉', 'andy_lu@colpal.com'),
  ];
  const nameToEmail = ctx._cll_buildNameToEmailMap_(userRows);

  assert.equal(ctx._cll_resolveEmailFromOwner_('卢少辉【andy_lu@colpal.com】', nameToEmail), 'andy_lu@colpal.com');
  assert.equal(ctx._cll_resolveEmailFromOwner_('yong_ji@colpal.com', nameToEmail), 'yong_ji@colpal.com');
  assert.equal(ctx._cll_resolveEmailFromOwner_('张长龙', nameToEmail), 'lyon_zhang@colpal.com');

  const qaRows = [
    {
      alarmId: 'CT_ASSIGNED_1',
      workshop: 'TB2',
      shift: '2',
      date: '2026-12-08',
      machineNo: 'H2FCS602',
      sku: 'C0000011352',
      productName: 'ProdA',
      standardVal: '37.0',
      minActual: 36.72,
      qaDisposition: '报废',
    },
  ];
  const closeloopMap = {
    CT_ASSIGNED_1: { AlarmID: 'CT_ASSIGNED_1', Status: '待处理', Owner: '张长龙', RejectReason: '需补充5-Why' },
  };
  const cfg = ctx._cll_parseConfigRows_([
    ['Key', 'Value'],
    ['ReviewerEmails', 'kelland_zhao@colpal.com, reviewer2@colpal.com'],
    ['ResponseOverdueDays', '3'],
  ]);

  const summary = ctx._cll_collectAndGroupOverdue_(qaRows, closeloopMap, cfg, nameToEmail, '2026-12-12');
  assert.equal(summary.totalOverdue, 1);
  assert.equal(summary.scrapTotal, 1);
  assert.equal(summary.groups.length, 1);

  const g = summary.groups[0];
  assert.equal(g.toEmail, 'lyon_zhang@colpal.com');
  assert.equal(g.recipientName, '张长龙');
  assert.deepEqual(Array.from(g.ccEmails), ['kelland_zhao@colpal.com', 'reviewer2@colpal.com']);
  assert.equal(g.items[0].routeType, 'assigned');
  assert.equal(g.items[0].rejectReason, '需补充5-Why');
});

test('未指派按车间默认路由、支持配置覆盖、兜底转审核人时 CC 自动去重', () => {
  const ctx = loadContext();
  const cfg = ctx._cll_parseConfigRows_([
    ['Key', 'Value'],
    ['ReviewerEmails', 'kelland_zhao@colpal.com'],
    ['WorkshopDefaultOwners', 'TB1:季勇【yong_ji@colpal.com】,TB2:卢少辉【andy_lu@colpal.com】'],
  ]);

  const qaRows = [
    { alarmId: 'CT_TB1', workshop: 'tb1', date: '2026-12-04', machineNo: 'H1HTA660', qaDisposition: '' },
    { alarmId: 'CT_TB2', workshop: 'TB2', date: '2026-12-08', machineNo: 'H2FCS602', qaDisposition: '报废' },
    { alarmId: 'CT_UNK', workshop: 'PK', date: '2026-12-05', machineNo: 'P100', qaDisposition: '放行' },
    { alarmId: 'CT_NOMAIL', workshop: 'TB1', date: '2026-12-06', machineNo: 'H1HTA661', qaDisposition: '' },
  ];
  const closeloopMap = {
    CT_NOMAIL: { AlarmID: 'CT_NOMAIL', Status: '待处理', Owner: '未知人员' },
  };

  const summary = ctx._cll_collectAndGroupOverdue_(qaRows, closeloopMap, cfg, {}, '2026-12-12');
  assert.equal(summary.totalOverdue, 4);
  const groups = Array.from(summary.groups);
  assert.equal(groups.length, 3);

  const tb2Group = groups.find((g) => g.toEmail === 'andy_lu@colpal.com');
  assert.equal(tb2Group.recipientName, '卢少辉');
  assert.equal(tb2Group.items[0].routeType, 'workshop_default');
  assert.deepEqual(Array.from(tb2Group.ccEmails), ['kelland_zhao@colpal.com']);

  const tb1Group = groups.find((g) => g.toEmail === 'yong_ji@colpal.com');
  assert.equal(tb1Group.recipientName, '季勇');
  assert.equal(tb1Group.items[0].routeType, 'workshop_default');
  assert.deepEqual(Array.from(tb1Group.ccEmails), ['kelland_zhao@colpal.com']);

  const fallbackGroup = groups.find((g) => g.toEmail === 'kelland_zhao@colpal.com');
  assert.equal(fallbackGroup.items.length, 2);
  assert.equal(fallbackGroup.items[0].routeType, 'reviewer_fallback');
  // 审核人本人作为收件人时，CC 不得重复包含自己
  assert.deepEqual(Array.from(fallbackGroup.ccEmails), []);
});

test('组内排序与 HTML 渲染：报废置顶、超期降序、含单条直达链接及 XSS 转义', () => {
  const ctx = loadContext();
  const qaRows = [
    { alarmId: 'CT_OLD_PASS', workshop: 'TB1', shift: '1', date: '2026-12-01', machineNo: 'M1', standardVal: '30', minActual: 29.1, qaDisposition: '放行' },
    { alarmId: 'CT_NEW_SCRAP', workshop: 'TB1', shift: '2', date: '2026-12-08', machineNo: 'M2', sku: 'SKU<1>', productName: 'Prod&2', standardVal: '30', minActual: 28.5, qaDisposition: '报废' },
    { alarmId: 'CT_MID_NONE', workshop: 'TB1', shift: '3', date: '2026-12-04', machineNo: 'M3', standardVal: '30', minActual: 29.0, qaDisposition: '' },
  ];
  const cfg = ctx._cll_parseConfigRows_([]);
  const summary = ctx._cll_collectAndGroupOverdue_(qaRows, {}, cfg, {}, '2026-12-12');
  const group = summary.groups[0];
  const orderedIds = Array.from(group.items, (it) => it.alarmId);
  assert.deepEqual(orderedIds, ['CT_NEW_SCRAP', 'CT_OLD_PASS', 'CT_MID_NONE']);

  const html = ctx._cll_buildOverdueEmailHtml_(group, summary);
  assert.match(html, /【周期低下限 RCA 超期提醒】3 条报警响应超期/);
  assert.match(html, /含 1 条 QA 报废，请优先闭环/);
  assert.match(html, /\?v=CycleLowLimitCloseloop&amp;alarmId=CT_NEW_SCRAP/);
  assert.match(html, /SKU&lt;1&gt; \/ Prod&amp;2/);
  assert.doesNotMatch(html, /SKU<1>/);
});

test('端到端 Mock：0 条超期静默不发信；DryRun 只记日志不发信；正式运行按人聚合发送', () => {
  function createMockEnv({ qaRows, closeloopRows = [], configRows = [['Key', 'Value'], ['ResponseOverdueDays', '3']], users = [] }) {
    const sentEmails = [];
    const logs = [];
    const dataSheets = {
      '班组QA记录表': { getDataRange: () => ({ getDisplayValues: () => [QA_HEADERS, ...qaRows] }) },
      EDS_Closeloop: { getDataRange: () => ({ getDisplayValues: () => [CLOSELOOP_HEADERS, ...closeloopRows] }) },
      EDS_Config: { getDataRange: () => ({ getDisplayValues: () => configRows }) },
    };
    const permSheets = {
      userID: { getDataRange: () => ({ getValues: () => users }) },
    };
    const ctx = loadContext({
      currentTimeZone: 'Asia/Shanghai',
      Utilities: {
        formatDate: () => '2026-12-12',
      },
      SpreadsheetApp: {
        openById: (id) => ({
          getSheetByName: (name) => (id === '12cIXDb8HXrjnnohakO61Jwg0y7JliaLknX3awkFiYVA' ? dataSheets[name] : permSheets[name]),
        }),
      },
      GmailApp: {
        sendEmail: (to, subject, body, opts) => {
          sentEmails.push({ to, subject, body, opts });
        },
      },
      writeLog: (func, status, detail, trigger, remark) => {
        logs.push({ func, status, detail, trigger, remark });
      },
    });
    return { ctx, sentEmails, logs };
  }

  // 1) 无超期静默
  {
    const env = createMockEnv({
      qaRows: [['CT_OK', 'TB2', '1', '2026-12-10', '08:00', 'P1', 'S1', 'M1', '36.5,36.8', '37.0', '放行', '', '', '']],
    });
    const res = env.ctx.sendCycleLowLimitOverdueReminder({ triggerType: 'scheduled' });
    assert.equal(res.totalOverdue, 0);
    assert.equal(env.sentEmails.length, 0);
    assert.equal(env.logs[0].status, '成功');
    assert.match(env.logs[0].detail, /跳过发送/);
  }

  // 2) DryRun 只预览不发信
  {
    const env = createMockEnv({
      qaRows: [
        ['CT_1', 'TB2', '2', '2026-12-08', '10:00', 'P1', 'S1', 'H2FCS602', '36.72,36.9', '37.0', '报废', '', '', ''],
        ['CT_2', 'TB1', '3', '2026-12-04', '02:00', 'P2', 'S2', 'H1HTA660', '28.34,28.9', '29.0', '', '', '', ''],
      ],
      closeloopRows: [
        ['CT_1', '待处理', '卢少辉', '', '', ''],
      ],
      users: [['t'], ['h'], makeUserRow('卢少辉', 'andy_lu@colpal.com')],
    });
    const res = env.ctx.sendCycleLowLimitOverdueReminderDryRun();
    assert.equal(res.dryRun, true);
    assert.equal(res.totalOverdue, 2);
    assert.equal(res.scrapTotal, 1);
    assert.equal(env.sentEmails.length, 0);
    assert.match(env.logs[0].detail, /\[DryRun\] 命中 2 条响应超期/);
  }

  // 3) 正式运行按责任人聚合发信并抄送审核人
  {
    const env = createMockEnv({
      qaRows: [
        ['CT_1', 'TB2', '2', '2026-12-08', '10:00', 'P1', 'S1', 'H2FCS602', '36.72,36.9', '37.0', '报废', '', '', ''],
        ['CT_2', 'TB1', '3', '2026-12-04', '02:00', 'P2', 'S2', 'H1HTA660', '28.34,28.9', '29.0', '', '', '', ''],
        ['CT_3', 'TB2', '1', '2026-12-01', '08:00', 'P3', 'S3', 'H2HTA651', '43.5,43.8', '44.0', '放行', '', '', ''],
      ],
      closeloopRows: [
        ['CT_1', '待处理', '卢少辉【andy_lu@colpal.com】', '', '', ''],
        ['CT_3', '待审核', '卢少辉【andy_lu@colpal.com】', '', '', ''], // 待审核不催
      ],
    });
    const res = env.ctx.sendCycleLowLimitOverdueReminder({ triggerType: 'scheduled' });
    assert.equal(res.dryRun, false);
    assert.equal(res.totalOverdue, 2);
    assert.equal(res.sentCount, 2);
    assert.equal(res.failedCount, 0);
    assert.equal(env.sentEmails.length, 2);

    const luMail = env.sentEmails.find((m) => m.to === 'andy_lu@colpal.com');
    assert.ok(luMail);
    assert.equal(luMail.opts.cc, 'kelland_zhao@colpal.com');
    assert.match(luMail.subject, /【含报废1条】1 条待处理（最长超期4天）/);
    assert.match(luMail.opts.htmlBody, /CT_1/);
    assert.doesNotMatch(luMail.opts.htmlBody, /CT_3/);

    const jiMail = env.sentEmails.find((m) => m.to === 'yong_ji@colpal.com');
    assert.ok(jiMail);
    assert.equal(jiMail.opts.cc, 'kelland_zhao@colpal.com');
    assert.match(jiMail.subject, /1 条待处理（最长超期8天）/);
    assert.match(jiMail.opts.htmlBody, /CT_2/);
  }
});
