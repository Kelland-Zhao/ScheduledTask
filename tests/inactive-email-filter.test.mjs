import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import path from 'node:path';

const ROOT = path.resolve(import.meta.dirname, '..');

function loadScripts(files, extraGlobals = {}) {
  const ctx = {
    console: { log() {}, warn() {}, error() {} },
    Utilities: { formatDate: () => '2027-01-01' },
    GmailApp: { sendEmail() {} },
    SpreadsheetApp: { openById() { throw new Error('unexpected openById'); } },
    ...extraGlobals,
  };
  vm.createContext(ctx);
  for (const f of files) {
    const code = fs.readFileSync(path.join(ROOT, f), 'utf8');
    vm.runInContext(code, ctx, { filename: f });
  }
  return ctx;
}

test('filterActiveEmails: 大小写不敏感剔除停用邮箱、去重并保持顺序', () => {
  const ctx = loadScripts(['01 - Common.js']);
  const out = Array.from(ctx.filterActiveEmails([
    'alice@colpal.com',
    'Rey_zhang@colpal.com',
    '  yanjun_wang@colpal.com ',
    'ALICE@colpal.com',
    'MICHAEL_TAO@colpal.com',
    '',
    null,
    'bob@colpal.com',
  ]));
  assert.deepEqual(out, ['alice@colpal.com', 'bob@colpal.com']);
  assert.deepEqual(Array.from(ctx.filterActiveEmails(null)), []);
});

test('33 - 机台周期监控: _mc_getSCRecipients 与 _mc_getAlarmRecipients 过滤停用邮箱', () => {
  const rows = [
    ['H1'],
    ['SAPID', 'NAME', '', '', '', '', '', '', '', 'GMail', '', '', '', '', '工序', '职位'],
    ['1', '王燕君', '', '', '', '', '', '', '', 'yanjun_wang@colpal.com', '', '', '', '', 'INJ', 'IDL'],
    ['2', '张三', '', '', '', '', '', '', '', 'Rey_zhang@colpal.com', '', '', '', '', 'INJ', 'S&C'],
    ['3', '李四', '', '', '', '', '', '', '', 'valid_sc@colpal.com', '', '', '', '', 'INJ', 'S&C'],
    ['4', '王五', '', '', '', '', '', '', '', 'valid_idl@colpal.com', '', '', '', '', 'INJ', 'IDL'],
    ['5', '赵六', '', '', '', '', '', '', '', 'michael_tao@colpal.com', '', '', '', '', 'INJ', 'IDL'],
  ];
  const ctx = loadScripts(['01 - Common.js', '33 - 机台周期监控.js'], {
    SpreadsheetApp: {
      openById: () => ({
        getSheetByName: () => ({
          getDataRange: () => ({ getValues: () => rows }),
        }),
      }),
    },
  });

  assert.deepEqual(Array.from(ctx._mc_getSCRecipients()), ['valid_sc@colpal.com']);
  assert.deepEqual(Array.from(ctx._mc_getAlarmRecipients()), ['valid_sc@colpal.com', 'valid_idl@colpal.com']);
});

test('30 - 故障报告综合日报: _ur_getProcessRecipients 过滤 TO 与 CC 中的停用邮箱', () => {
  const ctx = loadScripts(['01 - Common.js', '30 - 故障报告综合日报.js']);
  const payload = {
    process: 'TF',
    sections: {
      A: [],
      B: [{ reviewStatus: '已退回', owner: '王某【michael_tao@colpal.com】' }],
      reviewing: [{ reviewer: '张某' }],
      C: [{ owner: '赵某【valid_owner@colpal.com】' }],
      D_unclosed: [{
        owner: '张某【Rey_zhang@colpal.com】',
        ownerEmails: ['Rey_zhang@colpal.com'],
        verifierEmails: ['yanjun_wang@colpal.com', 'valid_verifier@colpal.com'],
      }],
    },
  };
  const nameToUser = {
    '张某': { email: 'Rey_zhang@colpal.com', lineManager: 'michael_tao@colpal.com' },
    '赵某': { email: 'valid_owner@colpal.com', lineManager: 'valid_mgr@colpal.com' },
  };
  const processToAdmins = {
    TF: ['Rey_zhang@colpal.com', 'tf_admin@colpal.com'],
  };

  const res = ctx._ur_getProcessRecipients(payload, nameToUser, processToAdmins);
  assert.deepEqual(Array.from(res.to), ['tf_admin@colpal.com', 'valid_owner@colpal.com', 'valid_verifier@colpal.com']);
  assert.deepEqual(Array.from(res.cc), ['kelland_zhao@colpal.com', 'valid_mgr@colpal.com']);
});

test('30 - 故障报告综合日报: 仅剩停用邮箱时 _ur_sendProcessEmails 跳过发信', () => {
  const sent = [];
  const ctx = loadScripts(['01 - Common.js', '30 - 故障报告综合日报.js'], {
    GmailApp: { sendEmail: (...args) => sent.push(args) },
  });
  const payload = {
    process: 'TF',
    sections: {
      A: [],
      B: [],
      reviewing: [],
      C: [{ owner: '旧人【michael_tao@colpal.com】' }],
      D_unclosed: [],
    },
  };
  const count = ctx._ur_sendProcessEmails({ TF: payload }, { nameToUser: {}, processToAdmins: { TF: ['Rey_zhang@colpal.com'] } }, '手动');
  assert.equal(count, 0);
  assert.equal(sent.length, 0);
});

test('14 - 新品自动化CI项目邮件提醒: sendMilestoneEmail 过滤停用邮箱且全空时不发信', () => {
  const sent = [];
  const ctx = loadScripts(['01 - Common.js', '14 - 新品自动化CI项目邮件提醒.js'], {
    GmailApp: { sendEmail: (...args) => sent.push(args) },
  });

  // 1) 混合有效与停用邮箱
  ctx.sendMilestoneEmail(
    {
      leaderName: 'Test Leader',
      leaderEmail: 'Rey_zhang@colpal.com',
      projectType: 'CI',
      overdue: [{ project: 'P1', milestone: 'M1', targetDate: '2026-12-01', owner: 'A', daysDiff: -30 }],
      upcoming: [],
      ownerEmails: { 'michael_tao@colpal.com': true, 'valid_owner@colpal.com': true },
    },
    '2027-01-01',
    {
      supervisorMap: { 'Rey_zhang@colpal.com': 'yanjun_wang@colpal.com' },
      injAdminEmails: ['inj_admin@colpal.com', 'Rey_zhang@colpal.com'],
      newProductAdminEmails: [],
    }
  );
  assert.equal(sent.length, 1);
  assert.equal(sent[0][0], 'valid_owner@colpal.com');
  assert.equal(sent[0][3].cc, 'inj_admin@colpal.com,kelland_zhao@colpal.com');

  // 2) TO 全为停用邮箱 -> 跳过发信
  ctx.sendMilestoneEmail(
    {
      leaderName: 'Inactive Leader',
      leaderEmail: 'Rey_zhang@colpal.com',
      projectType: 'CI',
      overdue: [{ project: 'P2', milestone: 'M2', targetDate: '2026-12-01', owner: 'B', daysDiff: -30 }],
      upcoming: [],
      ownerEmails: { 'michael_tao@colpal.com': true },
    },
    '2027-01-01',
    {
      supervisorMap: {},
      injAdminEmails: [],
      newProductAdminEmails: [],
    }
  );
  assert.equal(sent.length, 1);
});
