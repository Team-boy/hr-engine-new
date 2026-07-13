import test from 'node:test';
import assert from 'node:assert/strict';

import {
  fieldListText,
  fieldMappingIssueSummary,
  fieldMappingExpectedText,
  fieldProfileReparseOptions,
  fieldMappingStatusTone,
  filterOutputValidationIssues,
  isOutputDownloadBlocked,
  outputValidationStatusText,
} from './outputValidationViewModel.mjs';

const issues = [
  {
    severity: 'error',
    rule_source: 'template_fidelity',
    sheet_name: '付款通知',
    code: 'formula_mismatch',
  },
  {
    severity: 'warning',
    rule_source: 'business_rule',
    sheet_name: '苏州-付款',
    code: 'amount_review',
  },
  {
    severity: 'info',
    rule_source: 'field_mapping',
    sheet_name: '',
    code: 'profile_used',
  },
];

test('filters output validation issues by severity sheet and source', () => {
  assert.deepEqual(
    filterOutputValidationIssues(issues, {
      severity: 'error',
      sheet: '付款通知',
      source: 'template_fidelity',
    }).map((issue) => issue.code),
    ['formula_mismatch'],
  );

  assert.deepEqual(
    filterOutputValidationIssues(issues, {
      severity: 'all',
      sheet: 'all',
      source: 'business_rule',
    }).map((issue) => issue.code),
    ['amount_review'],
  );
});

test('derives output download blocking state from validation and output status', () => {
  assert.equal(isOutputDownloadBlocked({ status: 'failed' }, { status: 'ready' }), true);
  assert.equal(isOutputDownloadBlocked({ status: 'passed' }, { status: 'validation_failed' }), true);
  assert.equal(isOutputDownloadBlocked({ status: 'passed' }, { status: 'ready' }), false);
});

test('renders stable validation status labels', () => {
  assert.equal(outputValidationStatusText('passed'), '通过');
  assert.equal(outputValidationStatusText('failed'), '阻断错误');
  assert.equal(outputValidationStatusText('unknown'), '未验收');
  assert.equal(outputValidationStatusText('custom'), 'custom');
});

test('derives field mapping tones and issue counts for upload preview', () => {
  assert.equal(fieldMappingStatusTone('matched'), 'ok');
  assert.equal(fieldMappingStatusTone('fallback_alias'), 'warning');
  assert.equal(fieldMappingStatusTone('suspicious'), 'warning');
  assert.equal(fieldMappingStatusTone('ambiguous'), 'error');

  assert.deepEqual(
    fieldMappingIssueSummary([
      { severity: 'error', blocking: true },
      { severity: 'warning', blocking: false },
      { severity: 'info', blocking: false },
    ]),
    {
      issue_count: 3,
      error_count: 1,
      warning_count: 1,
      info_count: 1,
      blocking_error_count: 1,
    },
  );
});

test('formats field mapping field lists and reparse options', () => {
  assert.equal(fieldListText(['姓名', '', '身份证号']), '姓名、身份证号');
  assert.equal(fieldListText([]), '-');
  assert.equal(
    fieldMappingExpectedText([
      { standard_field: '姓名', source_field: '员工姓名' },
      { standard_field: '本月计税工资', source_field: '计税工资' },
    ]),
    '姓名 -> 员工姓名、本月计税工资 -> 计税工资',
  );
  assert.deepEqual(
    fieldProfileReparseOptions(['标准B', '标准A', '标准B'], '标准A'),
    [
      { value: '标准A', label: '标准A（当前）' },
      { value: '标准B', label: '标准B' },
    ],
  );
});
