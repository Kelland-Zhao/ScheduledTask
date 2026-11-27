import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const code = fs.readFileSync(new URL('../08 - 辅导与反馈提醒.js', import.meta.url), 'utf8');

function user(name, email = '', process = '', supervisorEmail = '') {
  const values = new Array(61).fill('');
  values[1] = name;
  values[9] = email;
  values[14] = process;
  values[60] = supervisorEmail;
  return values;
}

function load(users) {
  const context = vm.createContext({
    PERMISSION_SPREADSHEET_ID: 'test-users',
    PERMISSION_SHEET_NAME: 'userID',
    SpreadsheetApp: {
      openById: () => ({
        getSheetByName: () => ({
          getLastRow: () => users.length + 2,
          getRange: () => ({ getValues: () => users }),
        }),
      }),
    },
  });
  vm.runInContext(code, context);
  return context;
}

test('同名空记录在前时，使用后续有邮箱记录的完整联系方式', () => {
  const context = load([
    user('测试工程师'),
    user('测试工程师', 'coach@example.com', 'TF', 'manager@example.com'),
  ]);
  const info = context._cf_buildUserMap()['测试工程师'];
  assert.equal(info.email, 'coach@example.com');
  assert.equal(info.process, 'TF');
  assert.equal(info.supervisorEmail, 'manager@example.com');
});

test('已有邮箱的记录不会被后续空记录或另一邮箱覆盖', () => {
  const context = load([
    user('测试工程师', 'first@example.com', 'TF', 'first-manager@example.com'),
    user('测试工程师'),
    user('测试工程师', 'second@example.com', 'PK', 'second-manager@example.com'),
  ]);
  const info = context._cf_buildUserMap()['测试工程师'];
  assert.equal(info.email, 'first@example.com');
  assert.equal(info.process, 'TF');
  assert.equal(info.supervisorEmail, 'first-manager@example.com');
});

test('姓名后缀归一化后也能从后续记录取得邮箱', () => {
  const context = load([
    user('测试工程师-Z', '   '),
    user('测试工程师_QC', ' COACH@EXAMPLE.COM ', 'TF'),
  ]);
  assert.equal(context._cf_buildUserMap()['测试工程师'].email, 'coach@example.com');
});

test('所有同名记录都没有邮箱时仍报告未匹配，不发送邮件', () => {
  const context = load([user('测试工程师'), user('测试工程师')]);
  const logs = [];
  context.writeLog = (...args) => logs.push(args);
  context.sendMail = () => assert.fail('无邮箱时不得发送邮件');
  const result = context._cf_sendProcessEmail('未知', [
    { coach: '测试工程师' },
  ], context._cf_buildUserMap(), '定时');
  assert.equal(result.success, false);
  assert.match(logs[0][2], /未找到邮箱: 测试工程师/);
});
