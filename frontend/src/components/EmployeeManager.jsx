import { useState, useEffect } from 'react';
import { employeeApi } from '../api/employeeApi';

const thStyle = { 
  padding: '12px 16px', 
  textAlign: 'left', 
  fontWeight: 600, 
  borderBottom: '2px solid #eee',
  background: '#f8f7f4'
};

const tdStyle = { padding: '12px 16px', borderBottom: '1px solid #f5f5f5' };

/**
 * 人员管理界面
 */
export default function EmployeeManager() {
  const [employees, setEmployees] = useState([]);
  const [loading, setLoading] = useState(false);
  const [page, setPage] = useState(1);
  const [total, setTotal] = useState(0);
  const [search, setSearch] = useState('');
  const [statistics, setStatistics] = useState(null);
  const [importing, setImporting] = useState(false);
  const [selectedEmployee, setSelectedEmployee] = useState(null);

  // 初始加载
  useEffect(() => {
    loadEmployees();
    loadStatistics();
  }, [page]);

  const loadEmployees = async () => {
    setLoading(true);
    try {
      const res = await employeeApi.list({ 
        page, 
        size: 50, 
        status: '在职' 
      });
      setEmployees(res.data || []);
      setTotal(res.total || 0);
    } catch (err) {
      console.error('加载人员列表失败:', err);
      alert('加载失败: ' + err.message);
    }
    setLoading(false);
  };

  const loadStatistics = async () => {
    try {
      const stats = await employeeApi.getStatistics();
      setStatistics(stats);
    } catch (err) {
      console.error('加载统计失败:', err);
    }
  };

  const handleSearch = async () => {
    if (!search.trim()) {
      loadEmployees();
      return;
    }
    
    setLoading(true);
    try {
      const res = await employeeApi.search(search, { page: 1, size: 50 });
      setEmployees(res.data || []);
      setTotal(res.total || 0);
      setPage(1);
    } catch (err) {
      console.error('搜索失败:', err);
      alert('搜索失败: ' + err.message);
    }
    setLoading(false);
  };

  const handleImport = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    
    setImporting(true);
    try {
      const res = await employeeApi.import(file);
      alert(res.message || '导入完成');
      loadEmployees();
      loadStatistics();
    } catch (err) {
      console.error('导入失败:', err);
      alert('导入失败: ' + err.message);
    }
    setImporting(false);
    // 清空文件选择
    e.target.value = '';
  };

  const handleStatusChange = async (id, newStatus) => {
    try {
      await employeeApi.updateStatus(id, newStatus);
      alert(`状态已更新为: ${newStatus}`);
      loadEmployees();
      loadStatistics();
    } catch (err) {
      console.error('更新状态失败:', err);
      alert('更新失败: ' + err.message);
    }
  };

  const handleViewDetail = async (id) => {
    try {
      const emp = await employeeApi.get(id);
      const salaryHistory = await employeeApi.getSalaryHistory(id);
      setSelectedEmployee({ ...emp, salaryHistory });
    } catch (err) {
      console.error('加载详情失败:', err);
      alert('加载失败: ' + err.message);
    }
  };

  return (
    <div style={{ padding: 24, maxWidth: 1200, margin: '0 auto' }}>
      {/* 标题栏 */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 24 }}>
        <h2 style={{ margin: 0 }}>人员管理</h2>
        <div style={{ display: 'flex', gap: 8 }}>
          <input
            type="file"
            accept=".xlsx,.xls"
            onChange={handleImport}
            style={{ display: 'none' }}
            id="import-file"
            disabled={importing}
          />
          <label htmlFor="import-file">
            <button 
              style={buttonStyle}
              disabled={importing}
            >
              {importing ? '导入中...' : '📥 导入Excel'}
            </button>
          </label>
          <button onClick={loadEmployees} style={buttonStyle}>
            🔄 刷新
          </button>
        </div>
      </div>

      {/* 统计卡片 */}
      {statistics && (
        <div style={{ 
          display: 'grid', 
          gridTemplateColumns: 'repeat(4, 1fr)', 
          gap: 16, 
          marginBottom: 24 
        }}>
          <StatCard 
            label="在职人数" 
            value={`${statistics.status?.['在职'] || 0}人`}
            color="#4caf50"
          />
          <StatCard 
            label="离职人数" 
            value={`${statistics.status?.['离职'] || 0}人`}
            color="#f44336"
          />
          <StatCard 
            label="社保类型数" 
            value={`${Object.keys(statistics.ss_type || {}).length}种`}
            color="#2196f3"
          />
          <StatCard 
            label="总人数" 
            value={`${statistics.status?.['在职'] + statistics.status?.['离职'] || 0}人`}
            color="#9c27b0"
          />
        </div>
      )}

      {/* 搜索栏 */}
      <div style={{ 
        background: '#fff', 
        borderRadius: 8, 
        padding: 16, 
        marginBottom: 16,
        display: 'flex',
        gap: 8
      }}>
        <input
          type="text"
          placeholder="搜索姓名/身份证/手机号..."
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          onKeyPress={(e) => e.key === 'Enter' && handleSearch()}
          style={{
            flex: 1,
            padding: '8px 12px',
            borderRadius: 4,
            border: '1px solid #ddd',
            fontSize: 14
          }}
        />
        <button onClick={handleSearch} style={buttonStyle}>
          🔍 搜索
        </button>
        {search && (
          <button 
            onClick={() => { setSearch(''); loadEmployees(); }} 
            style={buttonStyle}
          >
            清除
          </button>
        )}
      </div>

      {/* 人员列表 */}
      {loading ? (
        <div style={{ textAlign: 'center', padding: 40, color: '#888' }}>
          加载中...
        </div>
      ) : (
        <>
          <div style={{ 
            background: '#fff', 
            borderRadius: 8, 
            overflow: 'hidden',
            boxShadow: '0 1px 3px rgba(0,0,0,0.1)'
          }}>
            <table style={{ width: '100%', borderCollapse: 'collapse' }}>
              <thead>
                <tr>
                  <th style={thStyle}>姓名</th>
                  <th style={thStyle}>身份证号</th>
                  <th style={thStyle}>社保类型</th>
                  <th style={thStyle}>专项扣除</th>
                  <th style={thStyle}>状态</th>
                  <th style={thStyle}>操作</th>
                </tr>
              </thead>
              <tbody>
                {employees.length === 0 ? (
                  <tr>
                    <td colSpan="6" style={{ 
                      ...tdStyle, 
                      textAlign: 'center', 
                      padding: 40,
                      color: '#888'
                    }}>
                      暂无数据
                    </td>
                  </tr>
                ) : (
                  employees.map(emp => (
                    <tr 
                      key={emp.id} 
                      style={{ cursor: 'pointer' }}
                      onClick={() => handleViewDetail(emp.id)}
                    >
                      <td style={tdStyle}>
                        <strong>{emp.name}</strong>
                      </td>
                      <td style={{ ...tdStyle, fontFamily: 'monospace', fontSize: 12 }}>
                        {emp.id_number || '-'}
                      </td>
                      <td style={tdStyle}>
                        <span style={getBadgeStyle(emp.ss_type)}>
                          {emp.ss_type || '未分类'}
                        </span>
                      </td>
                      <td style={{ ...tdStyle, fontFamily: 'monospace' }}>
                        {employeeApi.fmtCurrency(emp.special_deduction || 0)}
                      </td>
                      <td style={tdStyle}>
                        <span style={{
                          ...statusBadgeStyle,
                          background: emp.status === '在职' ? '#e8f5e9' : '#ffebee',
                          color: emp.status === '在职' ? '#2e7d32' : '#c62828'
                        }}>
                          {emp.status}
                        </span>
                      </td>
                      <td style={tdStyle}>
                        <button
                          onClick={(e) => {
                            e.stopPropagation();
                            handleStatusChange(
                              emp.id, 
                              emp.status === '在职' ? '离职' : '在职'
                            );
                          }}
                          style={{
                            ...smallButtonStyle,
                            background: emp.status === '在职' ? '#ff9800' : '#4caf50'
                          }}
                        >
                          {emp.status === '在职' ? '标记离职' : '标记入职'}
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          {/* 分页 */}
          {total > 50 && (
            <div style={{ 
              display: 'flex', 
              justifyContent: 'center', 
              gap: 8, 
              marginTop: 16 
            }}>
              <button
                onClick={() => setPage(p => Math.max(1, p - 1))}
                disabled={page === 1}
                style={buttonStyle}
              >
                ← 上一页
              </button>
              <span style={{ padding: '8px 16px', color: '#666' }}>
                第 {page} 页 / 共 {Math.ceil(total / 50)} 页
              </span>
              <button
                onClick={() => setPage(p => p + 1)}
                disabled={page * 50 >= total}
                style={buttonStyle}
              >
                下一页 →
              </button>
            </div>
          )}
        </>
      )}

      {/* 人员详情弹窗 */}
      {selectedEmployee && (
        <EmployeeDetail 
          employee={selectedEmployee} 
          onClose={() => setSelectedEmployee(null)} 
        />
      )}
    </div>
  );
}

/**
 * 统计卡片组件
 */
function StatCard({ label, value, color }) {
  return (
    <div style={{ 
      background: '#fff', 
      borderRadius: 8, 
      padding: '16px 20px', 
      border: '1px solid #eee',
      borderLeft: `4px solid ${color}`
    }}>
      <div style={{ fontSize: 12, color: '#888', marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 20, fontWeight: 700, color }}>{value}</div>
    </div>
  );
}

/**
 * 人员详情弹窗组件
 */
function EmployeeDetail({ employee, onClose }) {
  return (
    <div style={{
      position: 'fixed',
      top: 0,
      left: 0,
      right: 0,
      bottom: 0,
      background: 'rgba(0,0,0,0.5)',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'center',
      zIndex: 1000
    }} onClick={onClose}>
      <div style={{
        background: '#fff',
        borderRadius: 12,
        padding: 24,
        maxWidth: 800,
        width: '90%',
        maxHeight: '80vh',
        overflow: 'auto'
      }} onClick={(e) => e.stopPropagation()}>
        <div style={{ 
          display: 'flex', 
          justifyContent: 'space-between', 
          alignItems: 'center',
          marginBottom: 24
        }}>
          <h3 style={{ margin: 0 }}>人员详情</h3>
          <button onClick={onClose} style={{
            background: 'none',
            border: 'none',
            fontSize: 24,
            cursor: 'pointer',
            color: '#666'
          }}>
            ×
          </button>
        </div>

        {/* 基本信息 */}
        <div style={{ marginBottom: 24 }}>
          <h4 style={{ borderBottom: '2px solid #eee', paddingBottom: 8 }}>基本信息</h4>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 12 }}>
            <InfoItem label="姓名" value={employee.name} />
            <InfoItem label="身份证号" value={employee.id_number} />
            <InfoItem label="性别" value={employee.gender} />
            <InfoItem label="年龄" value={employee.age} />
            <InfoItem label="手机号" value={employee.phone} />
            <InfoItem label="银行卡" value={employee.bank_card} />
            <InfoItem label="开户行" value={employee.bank_name} />
            <InfoItem label="社保类型" value={employee.ss_type} />
            <InfoItem label="专项扣除" value={employeeApi.fmtCurrency(employee.special_deduction)} />
            <InfoItem label="状态" value={employee.status} />
          </div>
        </div>

        {/* 工资历史 */}
        {employee.salaryHistory && employee.salaryHistory.length > 0 && (
          <div>
            <h4 style={{ borderBottom: '2px solid #eee', paddingBottom: 8 }}>工资历史</h4>
            <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
              <thead>
                <tr>
                  <th style={thStyle}>月份</th>
                  <th style={thStyle}>应发工资</th>
                  <th style={thStyle}>应税工资</th>
                  <th style={thStyle}>个税</th>
                  <th style={thStyle}>实发工资</th>
                </tr>
              </thead>
              <tbody>
                {employee.salaryHistory.map(record => (
                  <tr key={record.year_month}>
                    <td style={tdStyle}>{record.year_month}</td>
                    <td style={{ ...tdStyle, fontFamily: 'monospace' }}>
                      {employeeApi.fmtCurrency(record.pretax_salary)}
                    </td>
                    <td style={{ ...tdStyle, fontFamily: 'monospace' }}>
                      {employeeApi.fmtCurrency(record.taxable_salary)}
                    </td>
                    <td style={{ ...tdStyle, fontFamily: 'monospace' }}>
                      {employeeApi.fmtCurrency(record.actual_tax)}
                    </td>
                    <td style={{ ...tdStyle, fontFamily: 'monospace' }}>
                      {employeeApi.fmtCurrency(record.real_pay)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

/**
 * 信息项组件
 */
function InfoItem({ label, value }) {
  return (
    <div>
      <div style={{ fontSize: 11, color: '#888', marginBottom: 2 }}>{label}</div>
      <div style={{ fontSize: 14, fontWeight: 500 }}>{value || '-'}</div>
    </div>
  );
}

// 样式常量
const buttonStyle = {
  padding: '8px 16px',
  borderRadius: 4,
  border: 'none',
  background: '#1a1a2e',
  color: '#fff',
  fontSize: 13,
  cursor: 'pointer',
  fontWeight: 500
};

const smallButtonStyle = {
  padding: '4px 8px',
  borderRadius: 3,
  border: 'none',
  color: '#fff',
  fontSize: 11,
  cursor: 'pointer'
};

const statusBadgeStyle = {
  padding: '2px 8px',
  borderRadius: 4,
  fontSize: 11,
  fontWeight: 600
};

function getBadgeStyle(ssType) {
  if (!ssType) return { background: '#f5f5f5', color: '#999', padding: '2px 8px', borderRadius: 4, fontSize: 11, fontWeight: 600 };
  if (ssType.includes('五险')) return { background: '#e8f5e9', color: '#2e7d32', padding: '2px 8px', borderRadius: 4, fontSize: 11, fontWeight: 600 };
  if (ssType.includes('单工伤')) return { background: '#e3f2fd', color: '#1565c0', padding: '2px 8px', borderRadius: 4, fontSize: 11, fontWeight: 600 };
  if (ssType.includes('商保')) return { background: '#fff3e0', color: '#e65100', padding: '2px 8px', borderRadius: 4, fontSize: 11, fontWeight: 600 };
  return { background: '#f5f5f5', color: '#999', padding: '2px 8px', borderRadius: 4, fontSize: 11, fontWeight: 600 };
}
