export const outputValidationStatusLabel = {
  passed: '通过',
  failed: '阻断错误',
  unknown: '未验收',
};

export function outputValidationStatusText(status) {
  return outputValidationStatusLabel[status] || status || '-';
}

export function filterOutputValidationIssues(
  issues,
  { severity = 'all', sheet = 'all', source = 'all' } = {},
) {
  return (issues || []).filter((issue) => {
    if (severity !== 'all' && issue.severity !== severity) return false;
    if (sheet !== 'all' && issue.sheet_name !== sheet) return false;
    if (source !== 'all' && issue.rule_source !== source) return false;
    return true;
  });
}

export function isOutputDownloadBlocked(validation, output) {
  return validation?.status === 'failed' || output?.status === 'validation_failed';
}

export function fieldMappingStatusTone(status) {
  if (status === 'ambiguous') return 'error';
  if (['missing', 'suspicious', 'fallback_alias'].includes(status)) return 'warning';
  return 'ok';
}

export function fieldMappingIssueSummary(issues = []) {
  const summary = {
    issue_count: issues.length,
    error_count: 0,
    warning_count: 0,
    info_count: 0,
    blocking_error_count: 0,
  };
  for (const issue of issues) {
    if (issue.severity === 'error') summary.error_count += 1;
    else if (issue.severity === 'warning') summary.warning_count += 1;
    else if (issue.severity === 'info') summary.info_count += 1;
    if (issue.blocking) summary.blocking_error_count += 1;
  }
  return summary;
}

export function fieldListText(fields = []) {
  const cleaned = (fields || []).map((field) => String(field || '').trim()).filter(Boolean);
  return cleaned.length ? cleaned.join('、') : '-';
}

export function fieldMappingExpectedText(fields = []) {
  const cleaned = (fields || [])
    .map((field) => {
      const standard = String(field.standard_field || '').trim();
      const source = String(field.source_field || '').trim();
      if (!standard) return '';
      return `${standard} -> ${source || '-'}`;
    })
    .filter(Boolean);
  return cleaned.length ? cleaned.join('、') : '-';
}

export function fieldProfileReparseOptions(profiles = [], currentProfile = '') {
  const current = String(currentProfile || '').trim();
  const seen = new Set();
  const ordered = [current, ...(profiles || [])]
    .map((profile) => String(profile || '').trim())
    .filter(Boolean)
    .filter((profile) => {
      if (seen.has(profile)) return false;
      seen.add(profile);
      return true;
    })
    .sort((a, b) => {
      if (a === current) return -1;
      if (b === current) return 1;
      return a.localeCompare(b, 'zh-CN');
    });
  return ordered.map((profile) => ({
    value: profile,
    label: profile === current ? `${profile}（当前）` : profile,
  }));
}
