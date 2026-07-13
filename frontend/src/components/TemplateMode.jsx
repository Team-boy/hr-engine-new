import { useEffect, useState } from 'react';
import './DatabaseMode.css';
import {
  fieldListText,
  fieldMappingExpectedText,
  fieldProfileReparseOptions,
  fieldMappingStatusTone,
  filterOutputValidationIssues,
  isOutputDownloadBlocked,
  outputValidationStatusText,
} from './outputValidationViewModel.mjs';

const API = '/api';
const fmt = (n) =>
  Number.isFinite(Number(n))
    ? Number(n).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
    : '-';

const jsonList = (value) => {
  if (Array.isArray(value)) return value;
  if (!value) return [];
  try {
    const parsed = JSON.parse(value);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
};

const fmtList = (value) => jsonList(value).filter(Boolean).join('、') || '-';

const sourceLabel = {
  excel: '表格',
  derived_from_real_pay: '按实发补算',
  derived_from_tax: '按个税补算',
  system_calculate: '系统计算',
};

const payLocationSourceLabel = {
  salary_row: '工资表',
  client_cooperation: '合作模式',
  file_default: '文件默认',
  unknown: '未知',
};

const matchStatusLabel = {
  matched: '已匹配',
  unmatched: '未匹配',
  missing: '缺失',
  ambiguous_pay_location: '发薪地歧义',
  dedicated_account_missing: '缺专用账户',
  ambiguous_dedicated_account: '专用账户歧义',
  dedicated_account_client_mismatch: '专用账户客户不匹配',
};

const fieldProfileSourceLabel = {
  client_info: '客户信息',
  frontend: '手动选择',
  client_cooperation: '客户合作模式',
  client_short: '客户简称',
  fallback: '默认别名',
};

const fieldMappingStatusLabel = {
  matched: '已命中',
  fallback_alias: '别名兜底',
  fallback_fixed_column: '固定列兜底',
  missing: '缺失',
  suspicious: '可疑',
  ambiguous: '歧义',
};

const fieldMappingSourceLabel = {
  profile: 'Profile',
  alias: '默认别名',
  fixed_column: '固定列',
};

const toneClass = (tone) => {
  if (tone === 'error') return 'status-error';
  if (tone === 'warning') return 'status-warn';
  return 'status-ok';
};

const severityLabel = {
  error: '错误',
  warning: '警告',
  info: '信息',
};

const ruleSourceLabel = {
  business_rule: '业务规则',
  template_fidelity: '模板保真',
  field_mapping: '字段映射',
  master_data: '主数据',
};

export default function TemplateMode() {
  const [file, setFile] = useState(null);
  const [calculationMode, setCalculationMode] = useState('passthrough');
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState({ type: 'success', text: '' });
  const [error, setError] = useState(null);
  const [masterVersion, setMasterVersion] = useState(null);
  const [masterVersions, setMasterVersions] = useState([]);
  const [masterIssues, setMasterIssues] = useState([]);
  const [templateVersion, setTemplateVersion] = useState(null);
  const [templateVersions, setTemplateVersions] = useState([]);
  const [cooperationVersion, setCooperationVersion] = useState(null);
  const [cooperationVersions, setCooperationVersions] = useState([]);
  const [cooperationModes, setCooperationModes] = useState([]);
  const [cooperationIssues, setCooperationIssues] = useState([]);
  const [fieldMappingVersion, setFieldMappingVersion] = useState(null);
  const [fieldMappingVersions, setFieldMappingVersions] = useState([]);
  const [fieldMappingIssues, setFieldMappingIssues] = useState([]);
  const [fieldProfiles, setFieldProfiles] = useState([]);
  const [fieldProfile, setFieldProfile] = useState('');
  const [reparseFieldProfile, setReparseFieldProfile] = useState('');
  const [batches, setBatches] = useState([]);
  const [batch, setBatch] = useState(null);
  const [preview, setPreview] = useState(null);
  const [taxResults, setTaxResults] = useState(null);
  const [documentPlan, setDocumentPlan] = useState(null);
  const [output, setOutput] = useState(null);
  const [rowFilter, setRowFilter] = useState('all');
  const [outputValidation, setOutputValidation] = useState(null);
  const [validationSeverityFilter, setValidationSeverityFilter] = useState('all');
  const [validationSheetFilter, setValidationSheetFilter] = useState('all');
  const [validationSourceFilter, setValidationSourceFilter] = useState('all');

  const requestJson = async (url, options = {}) => {
    const res = await fetch(url, options);
    if (!res.ok) {
      const err = await res.json().catch(() => null);
      throw new Error(err?.detail || `请求失败：${url}`);
    }
    return res.json();
  };

  const loadMasterIssues = async (versionId) => {
    if (!versionId) {
      setMasterIssues([]);
      return;
    }
    const data = await requestJson(`${API}/ur/master-data/versions/${versionId}/issues`);
    setMasterIssues(data.issues || []);
  };

  const loadVersions = async () => {
    const data = await requestJson(`${API}/ur/master-data/versions`);
    const versions = data.versions || [];
    setMasterVersions(versions);
    const active = versions.find((v) => v.status === 'active') || versions[0];
    if (active) {
      setMasterVersion({
        version_id: active.id,
        version_name: active.version_name,
        location_count: active.location_count,
        validation_summary: {
          issue_count: active.issue_count,
          error_count: active.error_count,
          warning_count: active.warning_count,
        },
      });
      await loadMasterIssues(active.id);
    } else {
      setMasterVersion(null);
      setMasterIssues([]);
    }
  };

  const loadTemplateVersions = async () => {
    const data = await requestJson(`${API}/ur/template-versions`);
    const versions = data.versions || [];
    setTemplateVersions(versions);
    setTemplateVersion(versions.find((v) => v.status === 'active') || versions[0] || null);
  };

  const loadClientCooperation = async () => {
    const data = await requestJson(`${API}/ur/client-cooperation/versions`);
    const versions = data.versions || [];
    const active = versions.find((v) => v.status === 'active') || versions[0] || null;
    setCooperationVersions(versions);
    setCooperationVersion(active);
    if (!active?.id) {
      setCooperationModes([]);
      setCooperationIssues([]);
      return;
    }
    const [modes, issues] = await Promise.all([
      requestJson(`${API}/ur/client-cooperation/modes?version_id=${active.id}`),
      requestJson(`${API}/ur/client-cooperation/versions/${active.id}/issues`),
    ]);
    setCooperationModes(modes.modes || []);
    setCooperationIssues(issues.issues || []);
  };

  const loadBatches = async () => {
    const data = await requestJson(`${API}/ur/batches?limit=20`);
    setBatches(data.batches || []);
  };

  const loadFieldProfiles = async () => {
    const data = await requestJson(`${API}/ur/field-profiles`);
    setFieldProfiles(data.profiles || []);
  };

  const loadFieldMappingIssues = async (versionId) => {
    if (!versionId) {
      setFieldMappingIssues([]);
      return;
    }
    const data = await requestJson(`${API}/ur/field-mapping/versions/${versionId}/issues`);
    setFieldMappingIssues(data.issues || []);
  };

  const loadFieldMappingVersions = async () => {
    const data = await requestJson(`${API}/ur/field-mapping/versions`);
    const versions = data.versions || [];
    const active = versions.find((v) => v.status === 'active') || versions[0] || null;
    setFieldMappingVersions(versions);
    setFieldMappingVersion(active);
    await loadFieldMappingIssues(active?.id);
  };

  useEffect(() => {
    run(async () => {
      await loadVersions();
      await loadTemplateVersions();
      await loadClientCooperation();
      await loadFieldMappingVersions();
      await loadFieldProfiles();
      await loadBatches();
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const run = async (fn) => {
    setLoading(true);
    setError(null);
    try {
      await fn();
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  const handleImportMaster = () => run(async () => {
    const fd = new FormData();
    fd.append('version_name', `front-${Date.now()}`);
    const data = await requestJson(`${API}/ur/master-data/import`, { method: 'POST', body: fd });
    setMasterVersion(data);
    await loadVersions();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `主数据版本 ${data.version_id} 已导入，发薪地 ${data.location_count} 条，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleActivateMaster = (versionId) => run(async () => {
    const data = await requestJson(`${API}/ur/master-data/versions/${versionId}/activate`, { method: 'POST' });
    await loadVersions();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `主数据版本 ${versionId} 已设为生效，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleRefreshTemplate = () => run(async () => {
    const fd = new FormData();
    fd.append('version_name', `front-template-${Date.now()}`);
    const data = await requestJson(`${API}/ur/template-versions/refresh`, { method: 'POST', body: fd });
    await loadTemplateVersions();
    setMessage({
      type: 'success',
      text: `模板版本 ${data.version?.id || '-'} 已登记${data.created ? '' : '，当前文件内容未变化'}`,
    });
  });

  const handleActivateTemplate = (versionId) => run(async () => {
    await requestJson(`${API}/ur/template-versions/${versionId}/activate`, { method: 'POST' });
    await loadTemplateVersions();
    setMessage({ type: 'success', text: `模板版本 ${versionId} 已设为生效` });
  });

  const handleImportCooperation = () => run(async () => {
    const fd = new FormData();
    fd.append('version_name', `front-cooperation-${Date.now()}`);
    if (masterVersion?.version_id) {
      fd.append('master_version_id', masterVersion.version_id);
    }
    const data = await requestJson(`${API}/ur/client-cooperation/import`, { method: 'POST', body: fd });
    await loadClientCooperation();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `客户合作模式版本 ${data.version_id} 已导入，客户 ${data.mode_count} 个，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleActivateCooperation = (versionId) => run(async () => {
    const fd = new FormData();
    if (masterVersion?.version_id) {
      fd.append('master_version_id', masterVersion.version_id);
    }
    const data = await requestJson(`${API}/ur/client-cooperation/versions/${versionId}/activate`, { method: 'POST', body: fd });
    await loadClientCooperation();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `客户合作模式版本 ${versionId} 已设为生效，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleImportFieldMapping = () => run(async () => {
    const fd = new FormData();
    fd.append('version_name', `front-field-mapping-${Date.now()}`);
    const data = await requestJson(`${API}/ur/field-mapping/import`, { method: 'POST', body: fd });
    await loadFieldMappingVersions();
    await loadFieldProfiles();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `字段规范版本 ${data.version_id} 已导入，范本 ${data.profile_count || 0} 个，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleActivateFieldMapping = (versionId) => run(async () => {
    const data = await requestJson(`${API}/ur/field-mapping/versions/${versionId}/activate`, { method: 'POST' });
    await loadFieldMappingVersions();
    await loadFieldProfiles();
    setMessage({
      type: data.validation_summary?.error_count ? 'error' : 'success',
      text: `字段规范版本 ${versionId} 已设为生效，校验问题 ${data.validation_summary?.issue_count || 0} 条`,
    });
  });

  const handleFileChange = (f) => {
    setFile(f || null);
    setBatch(null);
    setPreview(null);
    setTaxResults(null);
    setDocumentPlan(null);
    setOutput(null);
    setOutputValidation(null);
    setRowFilter('all');
    setValidationSeverityFilter('all');
    setValidationSheetFilter('all');
    setValidationSourceFilter('all');
    setError(null);
    setMessage({ type: 'success', text: '' });
  };

  const handleUpload = () => run(async () => {
    if (!file) {
      throw new Error('请先选择工资结果表');
    }
    if (!file.name.match(/\.xlsx?$/i)) {
      throw new Error('工资结果表只支持 .xlsx/.xls 文件');
    }
    if (!masterVersion?.version_id) {
      throw new Error('请先导入并确认生效的主数据版本');
    }
    if (!templateVersion?.id) {
      throw new Error('请先登记并确认生效的输出模板版本');
    }
    const fd = new FormData();
    fd.append('file', file);
    fd.append('calculation_mode', calculationMode);
    fd.append('master_version_id', masterVersion.version_id);
    if (fieldProfile.trim()) {
      fd.append('field_profile', fieldProfile.trim());
    }
    const data = await requestJson(`${API}/ur/batches`, { method: 'POST', body: fd });
    setBatch(data);
    const nextPreview = await requestJson(`${API}/ur/batches/${data.batch_id}/preview`);
    setPreview(nextPreview);
    setReparseFieldProfile(nextPreview.summary?.field_profile_name || fieldProfile.trim() || '');
    setTaxResults(null);
    setDocumentPlan(null);
    setOutput(null);
    setOutputValidation(null);
    setMessage({
      type: data.error_count ? 'error' : 'success',
      text: `批次 ${data.batch_id} 已解析，补算 ${data.derived_count} 人，错误 ${data.error_count} 条，警告 ${data.warning_count} 条`,
    });
    await loadBatches();
  });

  const loadBatchDetail = async (batchId) => {
    const detail = await requestJson(`${API}/ur/batches/${batchId}`);
    setBatch({
      batch_id: detail.batch.id,
      calculation_mode: detail.batch.calculation_mode,
      master_version_id: detail.batch.master_version_id,
      cooperation_version_id: detail.batch.cooperation_version_id,
      cooperation_mode_id: detail.batch.cooperation_mode_id,
      field_mapping_version_id: detail.batch.field_mapping_version_id,
      field_profile_name: detail.batch.field_profile_name,
      field_profile_source: detail.batch.field_profile_source,
      field_profile_matched: detail.batch.field_profile_matched,
      status: detail.batch.status,
    });
    setCalculationMode(detail.batch.calculation_mode || 'passthrough');
    setReparseFieldProfile(detail.batch.field_profile_name || '');
    setPreview(detail);
    setTaxResults(null);
    setDocumentPlan(null);
    const plan = await requestJson(`${API}/ur/batches/${batchId}/document-plan`);
    if (plan.item_count) {
      setDocumentPlan(plan);
    }
    const outputs = await requestJson(`${API}/ur/batches/${batchId}/outputs`);
    const latestOutput = outputs.outputs?.[0] || null;
    setOutput(latestOutput);
    if (latestOutput) {
      const validation = await requestJson(`${API}/ur/batches/${batchId}/output-validation`);
      setOutputValidation(validation);
    } else {
      setOutputValidation(null);
    }
  };

  const handleSelectBatch = (batchId) => run(async () => {
    await loadBatchDetail(batchId);
    setMessage({ type: 'success', text: `已加载历史批次 ${batchId}` });
  });

  const handleReparseBatch = () => run(async () => {
    if (!batch?.batch_id) {
      throw new Error('请先选择一个批次');
    }
    const fd = new FormData();
    if (reparseFieldProfile.trim()) {
      fd.append('field_profile', reparseFieldProfile.trim());
    }
    const data = await requestJson(`${API}/ur/batches/${batch.batch_id}/reparse`, { method: 'POST', body: fd });
    await loadBatchDetail(data.batch_id);
    await loadBatches();
    setMessage({
      type: data.error_count ? 'error' : 'success',
      text: `已重新解析：原批次 ${data.source_batch_id} -> 新批次 ${data.batch_id}，字段规范 ${reparseFieldProfile.trim() || '自动识别'}，错误 ${data.error_count} 条，警告 ${data.warning_count} 条`,
    });
  });

  const handleCalculate = () => run(async () => {
    if (!batch?.batch_id) {
      throw new Error('请先上传并解析工资表');
    }
    const calc = await requestJson(`${API}/ur/batches/${batch.batch_id}/calculate`, { method: 'POST' });
    const results = await requestJson(`${API}/ur/batches/${batch.batch_id}/tax-results`);
    const nextPreview = await requestJson(`${API}/ur/batches/${batch.batch_id}/preview`);
    setBatch((current) => ({ ...(current || {}), ...calc }));
    setTaxResults(results);
    setPreview(nextPreview);
    setDocumentPlan(null);
    setOutput(null);
    setOutputValidation(null);
    setMessage({
      type: calc.error_count ? 'error' : 'success',
      text: `${calculationMode === 'system_calculate' ? '系统计算' : '透传计算'}完成：成功 ${calc.ok_count} 人，错误 ${calc.error_count} 人，个税合计 ¥${fmt(calc.total_tax)}，实发合计 ¥${fmt(calc.total_real_pay)}`,
    });
    await loadBatches();
  });

  const handleDocumentPlan = () => run(async () => {
    if (!batch?.batch_id) {
      throw new Error('请先上传并解析工资表');
    }
    const plan = await requestJson(`${API}/ur/batches/${batch.batch_id}/document-plan`, { method: 'POST' });
    setDocumentPlan(plan);
    setOutput(null);
    setOutputValidation(null);
    setMessage({
      type: plan.validation?.error_count ? 'error' : 'success',
      text: `DocumentPlan 已生成：${plan.item_count || 0} 张单据，错误 ${plan.validation?.error_count || 0} 条，警告 ${plan.validation?.warning_count || 0} 条`,
    });
    await loadBatches();
  });

  const handleGenerateOutput = () => run(async () => {
    if (!batch?.batch_id) {
      throw new Error('请先上传并解析工资表');
    }
    if (summary.generation_blocked) {
      throw new Error(`当前批次存在阻断错误：${(summary.blocking_issue_codes || []).join('、') || '请查看错误与警告'}`);
    }
    if (!documentPlan?.item_count) {
      await requestJson(`${API}/ur/batches/${batch.batch_id}/document-plan`, { method: 'POST' });
    }
    const data = await requestJson(`${API}/ur/batches/${batch.batch_id}/outputs`, { method: 'POST' });
    setOutput(data);
    setOutputValidation(data.validation || null);
    if (data.template_version_id) {
      setTemplateVersion((current) => current?.id === data.template_version_id
        ? current
        : {
            id: data.template_version_id,
            version_name: data.template_version_name,
            status: 'active',
          });
    }
    setMessage({
      type: data.validation?.status === 'failed' ? 'error' : 'success',
      text: `输出文件已生成：${data.filename}，共 ${data.sheet_count} 个 Sheet，验收${outputValidationStatusText(data.validation?.status)}`,
    });
    await loadTemplateVersions();
    await loadBatches();
  });

  const handleDownloadOutput = () => {
    if (!batch?.batch_id) return;
    window.open(`${API}/ur/batches/${batch.batch_id}/outputs/latest/download`, '_blank');
  };

  const handleDownloadDebugOutput = () => {
    if (!batch?.batch_id) return;
    window.open(`${API}/ur/batches/${batch.batch_id}/outputs/latest/debug-download`, '_blank');
  };

  const handleValidateOutput = () => run(async () => {
    if (!batch?.batch_id) {
      throw new Error('请先选择一个批次');
    }
    const validation = await requestJson(`${API}/ur/batches/${batch.batch_id}/validate-output`, { method: 'POST' });
    setOutputValidation(validation);
    const outputs = await requestJson(`${API}/ur/batches/${batch.batch_id}/outputs`);
    setOutput(outputs.outputs?.[0] || output);
    setMessage({
      type: validation.status === 'failed' ? 'error' : 'success',
      text: `输出验收${outputValidationStatusText(validation.status)}：错误 ${validation.summary?.error_count || 0} 条，警告 ${validation.summary?.warning_count || 0} 条`,
    });
  });

  const summary = preview?.summary || {};
  const rows = preview?.rows_preview || [];
  const issues = preview?.issues || [];
  const fieldMappingDetails = preview?.field_mapping_details || [];
  const previewFieldMappingIssues = preview?.field_mapping_issues || [];
  const previewFieldMappingSummary = preview?.field_mapping_summary || {};
  const salaryActualFields = preview?.salary_actual_fields || [];
  const fieldMappingExpectedFields = preview?.field_mapping_expected_fields || [];
  const reparseProfileOptions = fieldProfileReparseOptions(fieldProfiles, summary.field_profile_name || batch?.field_profile_name || '');
  const filteredRows = rows.filter((row) => {
    if (rowFilter === 'all') return true;
    if (rowFilter === 'errors') return row.row_status === 'error';
    if (rowFilter === 'warnings') return issues.some((issue) => issue.row_id === row.id && issue.severity === 'warning');
    if (rowFilter === 'defaulted') return ['client_cooperation', 'file_default'].includes(row.pay_location_input_source);
    if (rowFilter === 'multi_account') return Number(row.pay_location_candidate_count || 0) > 1;
    return true;
  });
  const results = taxResults?.results || preview?.tax_results_preview || [];
  const planItems = documentPlan?.items || [];
  const planSummary = documentPlan?.summary || {};
  const planValidation = documentPlan?.validation || {};
  const validationIssues = outputValidation?.issues || [];
  const validationSummary = outputValidation?.summary || {};
  const validationSheets = Array.from(new Set(validationIssues.map((issue) => issue.sheet_name).filter(Boolean)));
  const validationSources = Array.from(new Set(validationIssues.map((issue) => issue.rule_source).filter(Boolean)));
  const filteredValidationIssues = filterOutputValidationIssues(validationIssues, {
    severity: validationSeverityFilter,
    sheet: validationSheetFilter,
    source: validationSourceFilter,
  });
  const downloadBlocked = isOutputDownloadBlocked(outputValidation, output);
  const readiness = [
    {
      label: '主数据',
      ok: Boolean(masterVersion?.version_id),
      text: masterVersion?.version_id ? `版本 ${masterVersion.version_id}` : '未导入',
    },
    {
      label: '账单模板',
      ok: Boolean(templateVersion?.id),
      text: templateVersion?.id ? `版本 ${templateVersion.id}` : '未登记',
    },
    {
      label: '合作模式',
      ok: Boolean(cooperationVersion?.id),
      text: cooperationVersion?.id ? `版本 ${cooperationVersion.id}` : '未导入',
    },
    {
      label: '字段规范',
      ok: Boolean(fieldMappingVersion?.id || fieldProfiles.length),
      text: fieldMappingVersion?.id ? `版本 ${fieldMappingVersion.id}` : `${fieldProfiles.length} 个范本`,
    },
    {
      label: '工资表',
      ok: Boolean(file || batch?.batch_id),
      text: file?.name || (batch?.batch_id ? `批次 ${batch.batch_id}` : '未选择'),
    },
    {
      label: '单据计划',
      ok: Boolean(documentPlan?.item_count),
      text: documentPlan?.item_count ? `${documentPlan.item_count} 张` : '未生成',
    },
  ];

  return (
    <div className="db-mode-container">
      <div className="header-section">
        <div className="header-content">
          <div className="title-group">
            <h1 className="main-title">薪税智算引擎 · UR 版本</h1>
            <p className="subtitle">主数据驱动 · 工资结果表上传、透传补算与单据计划预览</p>
          </div>
          <div className="header-actions">
            <button className="btn btn-link" onClick={handleImportMaster} disabled={loading}>
              导入最新主数据
            </button>
            <button className="btn btn-link" onClick={handleRefreshTemplate} disabled={loading}>
              登记模板版本
            </button>
            <button className="btn btn-link" onClick={handleImportCooperation} disabled={loading}>
              导入合作模式
            </button>
            <button className="btn btn-link" onClick={handleImportFieldMapping} disabled={loading}>
              导入字段规范
            </button>
          </div>
        </div>
      </div>

      {message.text && <div className={`message message-${message.type}`}>{message.text}</div>}
      {error && (
        <div className="message message-error">
          {error}
          <button className="btn-close" onClick={() => setError(null)}>×</button>
        </div>
      )}

      {loading && (
        <div className="loading-overlay">
          <div className="loading-content">
            <div className="loading-spinner"></div>
            <div className="loading-text">处理中，请稍候...</div>
          </div>
        </div>
      )}

      <div className="card import-card">
        <div className="card-header">
          <h2 className="card-title">上传工资结果表</h2>
        </div>
        <div className="card-body">
          <div className="form-row form-row-4col">
            <div className="form-group" style={{ flex: 1 }}>
              <label className="form-label">工资表（*.xlsx）</label>
              <div className="file-input-wrapper">
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  onChange={(e) => handleFileChange(e.target.files?.[0])}
                  className="file-input"
                  id="ur-file-input"
                />
                <label htmlFor="ur-file-input" className="file-input-label">
                  {file ? file.name : '选择文件...'}
                </label>
              </div>
            </div>
            <div className="form-group">
              <label className="form-label">批次模式</label>
              <select
                className="form-input"
                value={calculationMode}
                onChange={(e) => setCalculationMode(e.target.value)}
              >
                <option value="passthrough">透传模式</option>
                <option value="system_calculate">系统计算模式</option>
              </select>
            </div>
            <div className="form-group">
              <label className="form-label">工资字段规范</label>
              <input
                className="form-input"
                list="ur-field-profile-options"
                value={fieldProfile}
                onChange={(e) => setFieldProfile(e.target.value)}
                placeholder="自动识别"
              />
              <datalist id="ur-field-profile-options">
                {fieldProfiles.map((profile) => (
                  <option value={profile} key={profile} />
                ))}
              </datalist>
            </div>
            <div className="form-group">
              <label className="form-label">重新解析字段规范</label>
              <select
                className="form-input"
                value={reparseFieldProfile}
                onChange={(e) => setReparseFieldProfile(e.target.value)}
                disabled={!batch?.batch_id}
              >
                <option value="">自动识别</option>
                {reparseProfileOptions.map((option) => (
                  <option value={option.value} key={option.value}>
                    {option.label}
                  </option>
                ))}
              </select>
            </div>
            <div className="form-group form-group-actions" style={{ gap: 8, display: 'flex' }}>
              <button className="btn btn-primary" onClick={handleUpload} disabled={loading || !file}>
                解析预览
              </button>
              <button className="btn btn-link" onClick={handleReparseBatch} disabled={loading || !batch?.batch_id}>
                重新解析
              </button>
              <button className="btn btn-success" onClick={handleCalculate} disabled={loading || !batch?.batch_id}>
                {calculationMode === 'system_calculate' ? '系统计算' : '透传计算'}
              </button>
              <button className="btn btn-secondary" onClick={handleDocumentPlan} disabled={loading || !batch?.batch_id}>
                单据计划
              </button>
              <button className="btn btn-warning" onClick={handleGenerateOutput} disabled={loading || !batch?.batch_id || summary.generation_blocked}>
                生成输出
              </button>
            </div>
          </div>
        </div>
      </div>

      <div className="card preview-card">
        <div className="card-header">
          <h2 className="card-title">交付前检查</h2>
        </div>
        <div className="card-body">
          <div className="stats-row">
            {readiness.map((item) => (
              <div className="stat-item" key={item.label}>
                <span className="stat-label">{item.label}</span>
                <span className={`stat-value ${item.ok ? 'status-ok' : 'status-warn'}`}>
                  {item.text}
                </span>
              </div>
            ))}
          </div>
        </div>
      </div>

      <div className="card preview-card">
        <div className="card-header">
          <h2 className="card-title">主数据、模板、字段规范、合作模式与历史批次</h2>
          <div className="header-actions">
            <button className="btn btn-link" onClick={() => run(async () => { await loadVersions(); await loadTemplateVersions(); await loadClientCooperation(); await loadFieldMappingVersions(); await loadFieldProfiles(); await loadBatches(); })} disabled={loading}>
              刷新
            </button>
          </div>
        </div>
        <div className="card-body">
          <div className="stats-row" style={{ marginBottom: 12 }}>
            <div className="stat-item">
              <span className="stat-label">当前主数据</span>
              <span className="stat-value">{masterVersion?.version_id || '-'}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">当前模板</span>
              <span className="stat-value">{templateVersion?.id || '-'}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">当前合作模式</span>
              <span className="stat-value">{cooperationVersion?.id || '-'}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">当前字段规范</span>
              <span className="stat-value">{fieldMappingVersion?.id || '-'}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">主数据版本数</span>
              <span className="stat-value">{masterVersions.length}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">模板版本数</span>
              <span className="stat-value">{templateVersions.length}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">合作模式客户数</span>
              <span className="stat-value">{cooperationModes.length}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">字段规范范本</span>
              <span className="stat-value">{fieldProfiles.length}</span>
            </div>
            <div className="stat-item">
              <span className="stat-label">最近批次</span>
              <span className="stat-value">{batches.length}</span>
            </div>
          </div>
          {masterVersions.length > 0 && (
            <div className="table-wrapper" style={{ marginBottom: 16 }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>主数据版本</th>
                    <th>名称</th>
                    <th>状态</th>
                    <th>问题</th>
                    <th>导入时间</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {masterVersions.slice(0, 5).map((v) => (
                    <tr key={v.id}>
                      <td>{v.id}</td>
                      <td className="name-cell">{v.version_name}</td>
                      <td>{v.status}</td>
                      <td>{v.error_count || 0}/{v.warning_count || 0}</td>
                      <td>{v.imported_at || '-'}</td>
                      <td>
                        {v.status === 'active' ? '生效中' : (
                          <button className="btn btn-link" onClick={() => handleActivateMaster(v.id)} disabled={loading}>
                            启用
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {masterIssues.length > 0 && (
            <div style={{ marginBottom: 16 }}>
              <div className="message message-info" style={{ marginBottom: 12 }}>
                当前主数据版本 {masterVersion?.version_id || '-'} 校验问题：共 {masterIssues.length} 条
              </div>
              <div className="table-wrapper">
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>级别</th>
                      <th>代码</th>
                      <th>发薪地</th>
                      <th>公司</th>
                      <th>字段</th>
                      <th>说明</th>
                    </tr>
                  </thead>
                  <tbody>
                    {masterIssues.map((issue) => (
                      <tr key={issue.id}>
                        <td className={issue.severity === 'error' ? 'status-error' : 'status-warn'}>
                          {severityLabel[issue.severity] || issue.severity}
                        </td>
                        <td>{issue.code}</td>
                        <td>{issue.location_short_name || issue.location_full_name || '-'}</td>
                        <td className="name-cell">{issue.company_name || '-'}</td>
                        <td>{issue.field_name || '-'}</td>
                        <td>{issue.message}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
          {templateVersions.length > 0 && (
            <div className="table-wrapper" style={{ marginBottom: 16 }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>模板版本</th>
                    <th>名称</th>
                    <th>状态</th>
                    <th>Sheet</th>
                    <th>输出数</th>
                    <th>Hash</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {templateVersions.slice(0, 5).map((v) => (
                    <tr key={v.id}>
                      <td>{v.id}</td>
                      <td className="name-cell">{v.version_name}</td>
                      <td>{v.status}</td>
                      <td>{v.sheet_names?.length || 0}</td>
                      <td>{v.output_count || 0}</td>
                      <td>{v.template_sha256 ? v.template_sha256.slice(0, 10) : '-'}</td>
                      <td>
                        {v.status === 'active' ? '生效中' : (
                          <button className="btn btn-link" onClick={() => handleActivateTemplate(v.id)} disabled={loading}>
                            启用
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {fieldMappingVersions.length > 0 && (
            <div className="table-wrapper" style={{ marginBottom: 16 }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>字段规范版本</th>
                    <th>名称</th>
                    <th>状态</th>
                    <th>范本数</th>
                    <th>映射数</th>
                    <th>问题</th>
                    <th>导入时间</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {fieldMappingVersions.slice(0, 5).map((v) => (
                    <tr key={v.id}>
                      <td>{v.id}</td>
                      <td className="name-cell">{v.version_name}</td>
                      <td>{v.status}</td>
                      <td className="num-cell">{v.profile_count || 0}</td>
                      <td className="num-cell">{v.mapping_count || 0}</td>
                      <td>{v.error_count || 0}/{v.warning_count || 0}</td>
                      <td>{v.imported_at || '-'}</td>
                      <td>
                        {v.status === 'active' ? '生效中' : (
                          <button className="btn btn-link" onClick={() => handleActivateFieldMapping(v.id)} disabled={loading}>
                            启用
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {fieldMappingIssues.length > 0 && (
            <div style={{ marginBottom: 16 }}>
              <div className="message message-info" style={{ marginBottom: 12 }}>
                当前字段规范版本 {fieldMappingVersion?.id || '-'} 校验问题：共 {fieldMappingIssues.length} 条
              </div>
              <div className="table-wrapper">
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>级别</th>
                      <th>代码</th>
                      <th>范本</th>
                      <th>行号</th>
                      <th>字段</th>
                      <th>说明</th>
                    </tr>
                  </thead>
                  <tbody>
                    {fieldMappingIssues.map((issue) => (
                      <tr key={issue.id}>
                        <td className={issue.severity === 'error' ? 'status-error' : 'status-warn'}>
                          {severityLabel[issue.severity] || issue.severity}
                        </td>
                        <td>{issue.code}</td>
                        <td>{issue.profile_name || '-'}</td>
                        <td>{issue.row_index || '-'}</td>
                        <td>{issue.field_name || '-'}</td>
                        <td>{issue.message}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
          {cooperationVersions.length > 0 && (
            <div className="table-wrapper" style={{ marginBottom: 16 }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>合作版本</th>
                    <th>名称</th>
                    <th>状态</th>
                    <th>客户数</th>
                    <th>问题</th>
                    <th>导入时间</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {cooperationVersions.slice(0, 5).map((v) => (
                    <tr key={v.id}>
                      <td>{v.id}</td>
                      <td className="name-cell">{v.version_name}</td>
                      <td>{v.status}</td>
                      <td>{v.mode_count || 0}</td>
                      <td>{v.error_count || 0}/{v.warning_count || 0}</td>
                      <td>{v.imported_at || '-'}</td>
                      <td>
                        {v.status === 'active' ? '生效中' : (
                          <button className="btn btn-link" onClick={() => handleActivateCooperation(v.id)} disabled={loading}>
                            启用
                          </button>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {cooperationModes.length > 0 && (
            <div className="table-wrapper" style={{ marginBottom: 16 }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>客户简称</th>
                    <th>显示名称</th>
                    <th>默认发薪地</th>
                    <th>工资字段规范</th>
                    <th>模式选项</th>
                    <th>数据状态</th>
                  </tr>
                </thead>
                <tbody>
                  {cooperationModes.slice(0, 8).map((mode) => (
                    <tr key={mode.id}>
                      <td>{mode.client_short}</td>
                      <td className="name-cell">{mode.company_display_name || '-'}</td>
                      <td>{mode.default_pay_location || '-'}</td>
                      <td>{mode.salary_field_profile || '-'}</td>
                      <td>{fmtList(mode.mode_options)}</td>
                      <td>{mode.data_status || '-'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {cooperationIssues.length > 0 && (
            <div className="message message-info" style={{ marginBottom: 16 }}>
              {cooperationIssues.slice(0, 6).map((issue) => (
                <div key={issue.id}>{issue.severity} · {issue.code} · {issue.client_short || '-'} · {issue.message}</div>
              ))}
            </div>
          )}
          {batches.length > 0 && (
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>批次</th>
                    <th>客户</th>
                    <th>周期</th>
                    <th>模式</th>
                    <th>状态</th>
                    <th>工资行</th>
                    <th>错误</th>
                    <th>实发</th>
                    <th>输出</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {batches.map((b) => (
                    <tr key={b.id}>
                      <td>{b.id}</td>
                      <td>{b.client_short || b.client_name || '-'}</td>
                      <td>{b.service_period || '-'}</td>
                      <td>{b.calculation_mode}</td>
                      <td>{b.status}</td>
                      <td className="num-cell">{b.row_count || 0}</td>
                      <td className="num-cell">{b.error_count || 0}</td>
                      <td className="num-cell amount">¥{fmt(b.total_real_pay)}</td>
                      <td>{b.output_count || 0}</td>
                      <td>
                        <button className="btn btn-link" onClick={() => handleSelectBatch(b.id)} disabled={loading}>
                          查看
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>

      {output && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">输出文件</h2>
            <div className="header-actions">
              <button className="btn btn-link" onClick={handleValidateOutput} disabled={loading}>
                重新验收
              </button>
              {downloadBlocked && (
                <button className="btn btn-link" onClick={handleDownloadDebugOutput}>
                  下载问题文件
                </button>
              )}
              <button className="btn btn-success" onClick={handleDownloadOutput} disabled={downloadBlocked}>
                下载 Excel
              </button>
            </div>
          </div>
          <div className="card-body">
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">文件名</span>
                <span className="stat-value">{output.filename}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">Sheet 数</span>
                <span className="stat-value">{output.sheet_count || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">模板版本</span>
                <span className="stat-value">{output.template_version_id || templateVersion?.id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">验收状态</span>
                <span className={`stat-value ${downloadBlocked ? 'status-error' : 'status-ok'}`}>
                  {outputValidationStatusText(outputValidation?.status || output.validation_status)}
                </span>
              </div>
              <div className="stat-item">
                <span className="stat-label">错误</span>
                <span className="stat-value">{validationSummary.error_count ?? output.validation_error_count ?? 0}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">警告</span>
                <span className="stat-value">{validationSummary.warning_count ?? output.validation_warning_count ?? 0}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">阻断</span>
                <span className={`stat-value ${downloadBlocked ? 'status-error' : 'status-ok'}`}>
                  {validationSummary.blocking_error_count ?? output.validation_blocking_error_count ?? 0}
                </span>
              </div>
            </div>
            {downloadBlocked && (
              <div className="message message-error" style={{ marginTop: 12 }}>
                输出验收存在阻断错误，正式下载已禁用。请查看问题清单，修复规则或模板后重新生成。
              </div>
            )}
            {outputValidation && (
              <div style={{ marginTop: 16 }}>
                <div className="form-row" style={{ marginBottom: 12 }}>
                  <div className="form-group">
                    <label className="form-label">级别</label>
                    <select className="form-input" value={validationSeverityFilter} onChange={(e) => setValidationSeverityFilter(e.target.value)}>
                      <option value="all">全部</option>
                      <option value="error">错误</option>
                      <option value="warning">警告</option>
                      <option value="info">信息</option>
                    </select>
                  </div>
                  <div className="form-group">
                    <label className="form-label">Sheet</label>
                    <select className="form-input" value={validationSheetFilter} onChange={(e) => setValidationSheetFilter(e.target.value)}>
                      <option value="all">全部</option>
                      {validationSheets.map((sheet) => (
                        <option value={sheet} key={sheet}>{sheet}</option>
                      ))}
                    </select>
                  </div>
                  <div className="form-group">
                    <label className="form-label">来源</label>
                    <select className="form-input" value={validationSourceFilter} onChange={(e) => setValidationSourceFilter(e.target.value)}>
                      <option value="all">全部</option>
                      {validationSources.map((source) => (
                        <option value={source} key={source}>{ruleSourceLabel[source] || source}</option>
                      ))}
                    </select>
                  </div>
                </div>
                <div className="table-wrapper">
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th>级别</th>
                        <th>来源</th>
                        <th>代码</th>
                        <th>Sheet</th>
                        <th>单元格</th>
                        <th>期望值</th>
                        <th>实际值</th>
                        <th>阻断</th>
                        <th>说明</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredValidationIssues.length === 0 ? (
                        <tr>
                          <td colSpan={9} className="status-ok">当前筛选条件下无验收问题</td>
                        </tr>
                      ) : filteredValidationIssues.map((issue, idx) => (
                        <tr key={`${issue.code}-${issue.sheet_name}-${issue.cell}-${idx}`}>
                          <td className={issue.severity === 'error' ? 'status-error' : issue.severity === 'warning' ? 'status-warn' : 'status-ok'}>
                            {severityLabel[issue.severity] || issue.severity}
                          </td>
                          <td>{ruleSourceLabel[issue.rule_source] || issue.rule_source || '-'}</td>
                          <td>{issue.code}</td>
                          <td className="name-cell">{issue.sheet_name || '-'}</td>
                          <td>{issue.cell || '-'}</td>
                          <td className="name-cell">{issue.expected == null ? '-' : JSON.stringify(issue.expected)}</td>
                          <td className="name-cell">{issue.actual == null ? '-' : JSON.stringify(issue.actual)}</td>
                          <td>{issue.blocking ? '是' : '否'}</td>
                          <td>{issue.message}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {(masterVersion || batch) && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">当前批次</h2>
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">主数据版本</span>
                <span className="stat-value">{masterVersion?.version_id || batch?.master_version_id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">模板版本</span>
                <span className="stat-value">{templateVersion?.id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">合作模式</span>
                <span className="stat-value">{preview?.batch?.cooperation_version_id || batch?.cooperation_version_id || cooperationVersion?.id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">批次</span>
                <span className="stat-value">{batch?.batch_id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">状态</span>
                <span className="stat-value">{preview?.batch?.status || batch?.status || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">模式</span>
                <span className="stat-value">{batch?.calculation_mode || calculationMode}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">字段版本</span>
                <span className="stat-value">{summary.field_mapping_version_id || batch?.field_mapping_version_id || fieldMappingVersion?.id || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">字段规范</span>
                <span className="stat-value">
                  {summary.field_profile_name || batch?.field_profile_name || '自动识别'}
                  {summary.field_profile_source || batch?.field_profile_source
                    ? ` · ${fieldProfileSourceLabel[summary.field_profile_source || batch?.field_profile_source] || summary.field_profile_source || batch?.field_profile_source}`
                    : ''}
                </span>
              </div>
            </div>
          </div>
        </div>
      )}

      {preview && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">解析、账户匹配与审核</h2>
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">工资行</span>
                <span className="stat-value">{summary.row_count || 0}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">可输出</span>
                <span className={`stat-value ${summary.generation_blocked ? 'status-error' : 'status-ok'}`}>
                  {summary.generation_blocked ? '否' : '是'}
                </span>
              </div>
              <div className="stat-item">
                <span className="stat-label">合作命中</span>
                <span className="stat-value">{summary.cooperation_client_short || summary.cooperation_match_status || '-'}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">多候选账户</span>
                <span className="stat-value">{summary.candidate_account_rows || 0}行</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">合作补齐</span>
                <span className="stat-value">{summary.defaulted_from_cooperation_count || 0}行</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">普通账户兜底</span>
                <span className="stat-value">{summary.general_account_resolution_count || 0}行</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">专用账户</span>
                <span className="stat-value">{summary.dedicated_account_rows || 0}行</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">待系统计算</span>
                <span className="stat-value">{summary.needs_calculation_count || 0}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">错误</span>
                <span className="stat-value">{summary.issue_error_count || 0}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">警告</span>
                <span className="stat-value">{summary.issue_warning_count || 0}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">个税合计</span>
                <span className="stat-value amount">¥{fmt(summary.total_tax)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">实发合计</span>
                <span className="stat-value amount">¥{fmt(summary.total_real_pay)}</span>
              </div>
            </div>
          </div>
          <div className="card-body">
            {summary.generation_blocked && (
              <div className="message message-error" style={{ marginBottom: 12 }}>
                存在阻断错误，暂不能生成正式输出：{(summary.blocking_issue_codes || []).join('、') || '-'}
              </div>
            )}
            {fieldMappingDetails.length > 0 && (
              <div style={{ marginBottom: 16 }}>
                <div className={previewFieldMappingSummary.blocking_error_count ? 'message message-error' : 'message message-info'} style={{ marginBottom: 12 }}>
                  字段映射明细：Profile 命中 {summary.field_mapping_profile_count || 0} 项，默认别名 {summary.field_mapping_alias_count || 0} 项，缺失 {summary.field_mapping_missing_count || 0} 项，
                  字段问题 {previewFieldMappingSummary.issue_count || 0} 条，阻断 {previewFieldMappingSummary.blocking_error_count || 0} 条
                </div>
                <div className="message message-info" style={{ marginBottom: 12 }}>
                  工资总表实际字段：{fieldListText(salaryActualFields)}
                </div>
                <div className="message message-info" style={{ marginBottom: 12 }}>
                  当前字段规范期望字段：{fieldMappingExpectedText(fieldMappingExpectedFields)}
                </div>
                <div className="table-wrapper">
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th>标准字段</th>
                        <th>Profile 字段</th>
                        <th>实际字段</th>
                        <th>列</th>
                        <th>来源</th>
                        <th>状态</th>
                        <th>说明</th>
                      </tr>
                    </thead>
                    <tbody>
                      {fieldMappingDetails.slice(0, 60).map((item) => (
                        <tr key={item.standard_field}>
                          <td>{item.standard_field}</td>
                          <td>{item.configured_source_header || '-'}</td>
                          <td>{item.resolved_header || '-'}</td>
                          <td className="num-cell">{item.resolved_column || '-'}</td>
                          <td>{fieldMappingSourceLabel[item.resolution_source] || item.resolution_source || '-'}</td>
                          <td className={toneClass(fieldMappingStatusTone(item.status))}>
                            {fieldMappingStatusLabel[item.status] || item.status || '-'}
                          </td>
                          <td>{item.message || '-'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
            {previewFieldMappingIssues.length > 0 && (
              <div style={{ marginBottom: 16 }}>
                <div className="section-title">字段映射问题</div>
                <div className="table-wrapper">
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th>级别</th>
                        <th>编码</th>
                        <th>字段规范</th>
                        <th>标准字段</th>
                        <th>实际字段</th>
                        <th>阻断</th>
                        <th>说明</th>
                      </tr>
                    </thead>
                    <tbody>
                      {previewFieldMappingIssues.map((issue, idx) => (
                        <tr key={`${issue.code}-${issue.standard_field}-${idx}`}>
                          <td className={issue.severity === 'error' ? 'status-error' : issue.severity === 'warning' ? 'status-warn' : 'status-ok'}>
                            {severityLabel[issue.severity] || issue.severity || '-'}
                          </td>
                          <td>{issue.code || '-'}</td>
                          <td>{issue.profile_name || '-'}</td>
                          <td>{issue.standard_field || '-'}</td>
                          <td>{issue.source_field || '-'}</td>
                          <td className={issue.blocking ? 'status-error' : 'status-ok'}>{issue.blocking ? '是' : '否'}</td>
                          <td>{issue.message || '-'}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
            <div className="form-row" style={{ marginBottom: 12 }}>
              <div className="form-group">
                <label className="form-label">审核筛选</label>
                <select className="form-input" value={rowFilter} onChange={(e) => setRowFilter(e.target.value)}>
                  <option value="all">全部工资行</option>
                  <option value="errors">错误行</option>
                  <option value="warnings">警告行</option>
                  <option value="defaulted">发薪地补齐</option>
                  <option value="multi_account">多候选账户</option>
                </select>
              </div>
            </div>
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>姓名</th>
                    <th>发薪地</th>
                    <th>来源</th>
                    <th>匹配</th>
                    <th>候选</th>
                    <th>最终户名</th>
                    <th>账号</th>
                    <th>账户性质</th>
                    <th>适用性</th>
                    <th>说明</th>
                    <th>月计税工资</th>
                    <th>个税</th>
                    <th>个税来源</th>
                    <th>实发</th>
                    <th>实发来源</th>
                    <th>状态</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredRows.map((row) => (
                    <tr key={row.id}>
                      <td className="name-cell">{row.name || '-'}</td>
                      <td>{row.pay_location_raw || '-'}</td>
                      <td>{payLocationSourceLabel[row.pay_location_input_source] || row.pay_location_input_source || '-'}</td>
                      <td>{matchStatusLabel[row.pay_location_match_status] || row.pay_location_match_status || '-'}</td>
                      <td className="num-cell">{row.pay_location_candidate_count || 0}</td>
                      <td className="name-cell">{row.company_name || '-'}</td>
                      <td>{row.bank_account || '-'}</td>
                      <td>{row.account_type || '-'}</td>
                      <td>{row.applicability || '-'}</td>
                      <td>{row.pay_location_match_message || '-'}</td>
                      <td className="num-cell amount">¥{fmt(row.taxable_salary)}</td>
                      <td className="num-cell amount">¥{fmt(row.tax)}</td>
                      <td>{sourceLabel[row.tax_source] || row.tax_source || '-'}</td>
                      <td className="num-cell amount">¥{fmt(row.real_pay)}</td>
                      <td>{sourceLabel[row.real_pay_source] || row.real_pay_source || '-'}</td>
                      <td>{row.row_status}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {results.length > 0 && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">{calculationMode === 'system_calculate' ? '系统计算结果' : '透传计算结果'}</h2>
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">成功</span>
                <span className="stat-value">{taxResults?.summary?.ok_count || 0}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">错误</span>
                <span className="stat-value">{taxResults?.summary?.error_count || 0}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">个税</span>
                <span className="stat-value amount">¥{fmt(taxResults?.summary?.total_tax)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">实发</span>
                <span className="stat-value amount">¥{fmt(taxResults?.summary?.total_real_pay)}</span>
              </div>
            </div>
          </div>
          <div className="card-body">
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>姓名</th>
                    <th>月计税工资</th>
                    <th>个税</th>
                    <th>实发</th>
                    <th>计税月数</th>
                    <th>历史状态</th>
                    <th>累计已缴</th>
                    <th>差额</th>
                    <th>状态</th>
                    <th>问题</th>
                  </tr>
                </thead>
                <tbody>
                  {results.map((row) => (
                    <tr key={row.id}>
                      <td className="name-cell">{row.name || '-'}</td>
                      <td className="num-cell amount">¥{fmt(row.taxable_salary)}</td>
                      <td className="num-cell amount">¥{fmt(row.tax)}</td>
                      <td className="num-cell amount">¥{fmt(row.real_pay)}</td>
                      <td className="num-cell">{row.month_num || '-'}</td>
                      <td>{row.history_status || '-'}</td>
                      <td className="num-cell amount">¥{fmt(row.cum_paid_after)}</td>
                      <td className="num-cell">¥{fmt(row.difference)}</td>
                      <td>{row.result_status}</td>
                      <td>{row.issue_message || '-'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {planItems.length > 0 && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">DocumentPlan 单据计划</h2>
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">可生成</span>
                <span className={`stat-value ${summary.generation_blocked ? 'status-error' : 'status-ok'}`}>
                  {summary.generation_blocked ? '否' : '是'}
                </span>
              </div>
              <div className="stat-item">
                <span className="stat-label">单据数</span>
                <span className="stat-value">{documentPlan.item_count || planSummary.item_count || 0}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">员工数</span>
                <span className="stat-value">{planSummary.total_employee_count || 0}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">实发</span>
                <span className="stat-value amount">¥{fmt(planSummary.total_real_pay)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">个税</span>
                <span className="stat-value amount">¥{fmt(planSummary.total_tax)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">校验</span>
                <span className="stat-value">{planValidation.error_count || 0}/{planValidation.warning_count || 0}</span>
              </div>
            </div>
          </div>
          <div className="card-body">
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>单据类型</th>
                    <th>Sheet</th>
                    <th>分组</th>
                    <th>账户户名</th>
                    <th>账户性质</th>
                    <th>适用性</th>
                    <th>发薪地来源</th>
                    <th>合作显示名</th>
                    <th>人数</th>
                    <th>实发</th>
                    <th>个税</th>
                    <th>工资小计</th>
                    <th>服务费</th>
                    <th>税费</th>
                    <th>金额</th>
                    <th>口径</th>
                  </tr>
                </thead>
                <tbody>
                  {planItems.map((item, idx) => (
                    <tr key={item.id || `${item.document_type}-${idx}`}>
                      <td>{item.document_type}</td>
                      <td className="name-cell">{item.sheet_name}</td>
                      <td>{item.group_key || '-'}</td>
                      <td className="name-cell">{item.payee_name || '-'}</td>
                      <td>{item.payee_account_type || '-'}</td>
                      <td>{item.payee_applicability || '-'}</td>
                      <td>{fmtList(item.pay_location_input_sources)}</td>
                      <td className="name-cell">{item.cooperation_display_name || '-'}</td>
                      <td className="num-cell">{item.employee_count}</td>
                      <td className="num-cell amount">¥{fmt(item.real_pay_total)}</td>
                      <td className="num-cell amount">¥{fmt(item.tax_total)}</td>
                      <td className="num-cell amount">¥{fmt(item.wage_total)}</td>
                      <td className="num-cell amount">¥{fmt(item.service_fee_total)}</td>
                      <td className="num-cell amount">¥{fmt(item.tax_fee_total)}</td>
                      <td className="num-cell amount">¥{fmt(item.grand_total)}</td>
                      <td>{item.amount_policy}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {planValidation.issues?.length > 0 && (
              <div className="message message-info" style={{ marginTop: 12 }}>
                {planValidation.issues.slice(0, 5).map((issue, idx) => (
                  <div key={idx}>{issue.severity} · {issue.code} · {issue.message}</div>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {issues.length > 0 && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">错误与警告</h2>
          </div>
          <div className="card-body">
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>级别</th>
                    <th>代码</th>
                    <th>说明</th>
                  </tr>
                </thead>
                <tbody>
                  {issues.slice(0, 80).map((issue) => (
                    <tr key={issue.id}>
                      <td className={issue.severity === 'error' ? 'status-error' : 'status-warn'}>
                        {severityLabel[issue.severity] || issue.severity}
                      </td>
                      <td>{issue.code}</td>
                      <td>{issue.message}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
