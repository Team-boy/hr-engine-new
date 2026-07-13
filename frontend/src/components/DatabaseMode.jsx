/**
 * 数据库模式主界面 - 现代化设计
 * 仅导入本月数据，自动从数据库继承上月状态
 */
import { useState, useEffect } from 'react';
import './DatabaseMode.css';

const API = '/api';
const fmt = (n) => n?.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) ?? '0.00';

const PAY_TYPES = ['正常工资', '绩效奖金', '补贴', '加班费', '年终奖', '其他'];

export default function DatabaseMode() {
  const [client, setClient] = useState('金榕汽车');
  const [yearMonth, setYearMonth] = useState(() => {
    const now = new Date();
    return `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}`;
  });
  
  const [employees, setEmployees] = useState([]);
  const [preview, setPreview] = useState(null);
  const [batches, setBatches] = useState([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [message, setMessage] = useState({ type: 'success', text: '' });
  
  const [importFile, setImportFile] = useState(null);
  const [payBatch, setPayBatch] = useState(1);
  const [payType, setPayType] = useState('正常工资');
  const [payDate, setPayDate] = useState('');

  const [calcResult, setCalcResult] = useState(null);
  const [showCalcLog, setShowCalcLog] = useState(false);

  const loadData = async () => {
    setLoading(true);
    setError(null);
    try {
      const fd = new FormData();
      fd.append('client', client);
      fd.append('year_month', yearMonth);
      
      const res = await fetch(`${API}/preview_db`, { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json().catch(() => null);
        if (res.status === 404) {
          setMessage({ type: 'info', text: `数据库中没有 ${client} ${yearMonth} 的数据，请先导入工资文件` });
          setPreview(null);
          setEmployees([]);
          setBatches([]);
          return;
        }
        throw new Error(err?.detail || '加载失败');
      }
      const data = await res.json();
      setPreview(data);
      setEmployees(data.employees_preview || []);
      setMessage({ type: 'success', text: '' });
    } catch (err) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  };

  const loadBatches = async () => {
    try {
      const qs = new URLSearchParams({ client }).toString();
      const res = await fetch(`${API}/pay_batches/${yearMonth}?${qs}`);
      if (res.ok) {
        const data = await res.json();
        setBatches(data.batches || []);
      }
    } catch (err) {
      console.error('加载批次失败:', err);
    }
  };

  useEffect(() => {
    loadData();
    loadBatches();
  }, [client, yearMonth]);

  const handleImport = async () => {
    if (!importFile) {
      setError('请选择Excel文件');
      return;
    }

    setLoading(true);
    setError(null);
    
    try {
      const fd = new FormData();
      fd.append('client', client);
      fd.append('year_month', yearMonth);
      fd.append('pay_batch', payBatch);
      fd.append('pay_type', payType);
      if (payDate) fd.append('pay_date', payDate);
      fd.append('file', importFile);

      const res = await fetch(`${API}/import_salary`, { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json().catch(() => null);
        throw new Error(err?.detail || '导入失败');
      }
      
      const data = await res.json();
      setMessage({ type: 'success', text: `✅ 成功导入 ${data.imported_count} 条记录（批次${data.pay_batch} - ${data.pay_type}）` });
      setImportFile(null);
      
      // 刷新数据
      await loadData();
      await loadBatches();
    } catch (err) {
      setError('导入失败: ' + err.message);
    } finally {
      // 确保 loading 总是被重置
      setLoading(false);
    }
  };

  const handleFileChange = (file) => {
    setImportFile(file || null);
  };

  const handleMerge = async () => {
    setLoading(true);
    setError(null);
    
    try {
      const fd = new FormData();
      fd.append('year_month', yearMonth);
      fd.append('client', client);

      const res = await fetch(`${API}/merge_salary`, { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json().catch(() => null);
        throw new Error(err?.detail || '合并失败');
      }
      
      const data = await res.json();
      setMessage({ type: 'success', text: `✅ 成功合并 ${data.merged_count} 条记录` });
      await loadData();
      await loadBatches();
    } catch (err) {
      setError('合并失败: ' + err.message);
    }
    setLoading(false);
  };

  const handleDeleteBatch = async (batch) => {
    if (!confirm(`确定删除批次 ${batch} 吗？此操作不可恢复。`)) return;
    
    setLoading(true);
    setError(null);
    
    try {
      const qs = new URLSearchParams({ client }).toString();
      const res = await fetch(`${API}/delete_batch/${yearMonth}/${batch}?${qs}`, { method: 'DELETE' });
      if (!res.ok) throw new Error('删除失败');
      
      const data = await res.json();
      setMessage({ type: 'success', text: `✅ 已删除批次 ${batch}，共 ${data.deleted_count} 条记录` });
      await loadData();
      await loadBatches();
    } catch (err) {
      setError('删除失败: ' + err.message);
    }
    setLoading(false);
  };

  const handleCalculate = async () => {
    if (!preview || preview.employee_count === 0) {
      setError('没有可计算的数据，请先导入工资数据');
      return;
    }

    setLoading(true);
    setError(null);
    setCalcResult(null);
    setShowCalcLog(false);
    
    try {
      const fd = new FormData();
      fd.append('client', client);
      fd.append('year_month', yearMonth);

      const res = await fetch(`${API}/calculate_db`, { method: 'POST', body: fd });
      if (!res.ok) {
        const err = await res.json().catch(() => null);
        throw new Error(err?.detail || '计算失败');
      }
      
      const data = await res.json();
      
      if (data.totals?.employee_count === 0) {
        setError('计算结果为0人，请检查导入的数据是否正确');
      } else {
        setCalcResult(data);
        setMessage({ type: 'success', text: '✅ 计算完成！' });
      }
    } catch (err) {
      setError('计算失败: ' + err.message);
    } finally {
      setLoading(false);
    }
  };

  const handleDownload = () => {
    if (!calcResult?.output_file) return;
    window.open(`${API}/download/${encodeURIComponent(calcResult.output_file)}`, '_blank');
  };

  return (
    <div className="db-mode-container">
      {/* 顶部标题区 */}
      <div className="header-section">
        <div className="header-content">
          <div className="title-group">
            <h1 className="main-title">薪税智算引擎</h1>
            <p className="subtitle">数据库模式 · 仅导入本月数据，自动继承历史状态</p>
          </div>
          <div className="header-actions">
            <button className="btn-icon" title="刷新数据" onClick={() => { loadData(); loadBatches(); }}>
              🔄
            </button>
          </div>
        </div>
      </div>

      {/* 消息提示 */}
      {message.text && (
        <div className={`message message-${message.type}`}>
          {message.text}
        </div>
      )}
      {error && (
        <div className="message message-error">
          ❌ {error}
          <button className="btn-close" onClick={() => setError(null)}>×</button>
        </div>
      )}
      
      {/* 全局Loading遮罩 */}
      {loading && (
        <div className="loading-overlay">
          <div className="loading-content">
            <div className="loading-spinner"></div>
            <div className="loading-text">处理中，请稍候...</div>
            <div className="loading-hint">大量数据处理可能需要一些时间</div>
          </div>
        </div>
      )}

      {/* 基本信息卡片 */}
      <div className="card info-card">
        <div className="card-header">
          <h2 className="card-title">📋 基本信息</h2>
        </div>
        <div className="card-body">
          <div className="form-row">
            <div className="form-group">
              <label className="form-label">客户名称</label>
              <input
                type="text"
                value={client}
                onChange={e => setClient(e.target.value)}
                className="form-input"
                placeholder="输入客户名称"
              />
            </div>
            <div className="form-group">
              <label className="form-label">计算月份</label>
              <input
                type="text"
                value={yearMonth}
                onChange={e => setYearMonth(e.target.value)}
                className="form-input"
                placeholder="格式：202503"
              />
            </div>
            <div className="form-group form-group-actions">
              <button
                className="btn btn-primary"
                onClick={() => { loadData(); loadBatches(); }}
                disabled={loading}
              >
                加载数据
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* 发放批次管理 */}
      {batches.length > 0 && (
        <div className="card batches-card">
          <div className="card-header">
            <h2 className="card-title">📊 发放批次 <span className="badge">{batches.length}</span></h2>
            <div className="card-actions">
              <button className="btn btn-warning" onClick={handleMerge} disabled={loading}>
                🔀 合并所有批次
              </button>
            </div>
          </div>
          <div className="card-body">
            <div className="table-wrapper">
              <table className="data-table">
                <thead>
                  <tr>
                    <th>批次</th>
                    <th>工资类型</th>
                    <th>人数</th>
                    <th>应发合计</th>
                    <th>应税合计</th>
                    <th>发放日期</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {batches.map((b, idx) => (
                    <tr key={idx} className="batch-row">
                      <td className="batch-num">批次 {b.batch}</td>
                      <td><span className="tag tag-type">{b.pay_type}</span></td>
                      <td className="num-cell">{b.count}人</td>
                      <td className="num-cell amount">¥{fmt(b.total_pretax)}</td>
                      <td className="num-cell amount">¥{fmt(b.total_taxable)}</td>
                      <td className="date-cell">{b.first_date || '-'}</td>
                      <td>
                        <button
                          className="btn btn-danger btn-sm"
                          onClick={() => handleDeleteBatch(b.batch)}
                          disabled={loading}
                        >
                          删除
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* 数据导入卡片 */}
      <div className="card import-card">
        <div className="card-header">
          <h2 className="card-title">📥 导入工资数据</h2>
        </div>
        <div className="card-body">
          <div className="import-form">
            <div className="form-row form-row-4col">
              <div className="form-group">
                <label className="form-label">发放批次</label>
                <input
                  type="number"
                  value={payBatch}
                  onChange={e => setPayBatch(parseInt(e.target.value) || 1)}
                  min="1"
                  className="form-input"
                />
              </div>
              <div className="form-group">
                <label className="form-label">工资类型</label>
                <select
                  value={payType}
                  onChange={e => setPayType(e.target.value)}
                  className="form-input"
                >
                  {PAY_TYPES.map(t => <option key={t} value={t}>{t}</option>)}
                </select>
              </div>
              <div className="form-group">
                <label className="form-label">发放日期 <span className="optional">(可选)</span></label>
                <input
                  type="date"
                  value={payDate}
                  onChange={e => setPayDate(e.target.value)}
                  className="form-input"
                />
              </div>
              <div className="form-group">
                <label className="form-label">Excel文件</label>
                <div className="file-input-wrapper">
                  <input
                    type="file"
                    accept=".xlsx,.xls"
                    onChange={e => handleFileChange(e.target.files?.[0])}
                    className="file-input"
                    id="salary-file-input"
                  />
                  <label htmlFor="salary-file-input" className="file-input-label">
                    {importFile ? importFile.name : '选择文件...'}
                  </label>
                </div>
              </div>
            </div>
            <div className="import-actions">
              <button
                className="btn btn-primary btn-lg"
                onClick={handleImport}
                disabled={loading || !importFile}
              >
                📤 导入数据
              </button>
            </div>
          </div>
        </div>
      </div>

      {/* 数据预览卡片 */}
      {preview && (
        <div className="card preview-card">
          <div className="card-header">
            <h2 className="card-title">👥 数据预览</h2>
            <div className="stats-row">
              <div className="stat-item">
                <span className="stat-label">员工数</span>
                <span className="stat-value">{preview.employee_count}人</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">应发合计</span>
                <span className="stat-value amount">¥{fmt(preview.total_pretax)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">应税合计</span>
                <span className="stat-value amount">¥{fmt(preview.total_taxable)}</span>
              </div>
              <div className="stat-item">
                <span className="stat-label">新增/减少</span>
                <span className="stat-value">
                  <span className="text-success">+{preview.changes?.added || 0}</span>
                  {' / '}
                  <span className="text-danger">-{preview.changes?.removed || 0}</span>
                </span>
              </div>
            </div>
          </div>
          <div className="card-body">
            <div className="table-wrapper table-scroll">
              <table className="data-table employee-table">
                <thead>
                  <tr>
                    <th>序号</th>
                    <th>姓名</th>
                    <th>社保类型</th>
                    <th>应发工资</th>
                    <th>应税工资</th>
                    <th>专项扣除</th>
                    <th>状态</th>
                  </tr>
                </thead>
                <tbody>
                  {employees.map((emp, idx) => (
                    <tr key={idx} className={emp.is_new ? 'row-new' : ''}>
                      <td>{idx + 1}</td>
                      <td className="name-cell">{emp.name}</td>
                      <td><span className="tag tag-ss">{emp.ss_type || '-'}</span></td>
                      <td className="num-cell">¥{fmt(emp.pretax)}</td>
                      <td className="num-cell">¥{fmt(emp.taxable)}</td>
                      <td className="num-cell">{emp.ded_note ? '✓' : '-'}</td>
                      <td>
                        {emp.is_new && <span className="badge-new">新增</span>}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* 计算操作卡片 */}
      <div className="card calc-card">
        <div className="card-header">
          <h2 className="card-title">🚀 计算引擎</h2>
        </div>
        <div className="card-body">
          <div className="calc-section">
            <button
              className="btn btn-success btn-xl"
              onClick={handleCalculate}
              disabled={loading || !preview || preview.employee_count === 0}
            >
              {loading ? '⏳ 计算中...' : '▶ 运行计算（数据库模式）'}
            </button>
            <p className="help-text">
              ✓ 自动合并多次发放 &nbsp;|&nbsp; 
              ✓ 自动继承上月状态 &nbsp;|&nbsp; 
              ✓ 无需上传上月Excel
            </p>
            {(!preview || preview.employee_count === 0) && (
              <p className="help-text" style={{ color: '#dc3545', marginTop: 8 }}>
                ⚠️ 当前没有工资数据，请先导入工资文件
              </p>
            )}
          </div>
        </div>
      </div>

      {/* 计算结果卡片 */}
      {calcResult && (
        <div className="card result-card">
          <div className="card-header">
            <h2 className="card-title">✅ 计算结果</h2>
            <button className="btn btn-primary" onClick={handleDownload}>
              📥 下载Excel
            </button>
          </div>
          <div className="card-body">
            <div className="results-grid">
              <div className="result-item result-highlight">
                <div className="result-label">处理人数</div>
                <div className="result-value">{calcResult.totals?.employee_count}人</div>
              </div>
              <div className="result-item">
                <div className="result-label">应发合计</div>
                <div className="result-value amount">¥{fmt(calcResult.totals?.total_pretax)}</div>
              </div>
              <div className="result-item">
                <div className="result-label">个税合计</div>
                <div className="result-value amount">¥{fmt(calcResult.totals?.total_actual_tax)}</div>
              </div>
              <div className="result-item">
                <div className="result-label">实发合计</div>
                <div className="result-value amount">¥{fmt(calcResult.totals?.total_real_pay)}</div>
              </div>
              <div className="result-item result-total">
                <div className="result-label">通知合计</div>
                <div className="result-value amount-lg">¥{fmt(calcResult.grand_total)}</div>
              </div>
            </div>

            {/* 计算日志 */}
            <div className="log-section">
              <button 
                className="btn btn-link" 
                onClick={() => setShowCalcLog(!showCalcLog)}
              >
                {showCalcLog ? '▼ 隐藏' : '▶ 显示'}计算日志 ({calcResult.log?.length || 0}条)
              </button>
              {showCalcLog && calcResult.log && (
                <div className="log-content">
                  {calcResult.log.map((line, idx) => (
                    <div key={idx} className="log-line">{line}</div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
