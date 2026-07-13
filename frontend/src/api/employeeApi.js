/**
 * 人员管理API调用封装
 */

const API = '/api';

/**
 * 格式化数字为货币格式
 */
const fmtCurrency = (n) => {
  if (n === null || n === undefined) return '0.00';
  return Number(n).toLocaleString('zh-CN', { 
    minimumFractionDigits: 2, 
    maximumFractionDigits: 2 
  });
};

/**
 * 人员管理API
 */
export const employeeApi = {
  /**
   * 查询人员列表（分页）
   * @param {Object} params - 查询参数
   * @param {string} params.status - 状态筛选：在职/离职
   * @param {string} params.ss_type - 社保类型筛选
   * @param {number} params.page - 页码
   * @param {number} params.size - 每页大小
   */
  list: async (params = {}) => {
    const qs = new URLSearchParams(params).toString();
    const res = await fetch(`${API}/employees?${qs}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 搜索人员
   * @param {string} keyword - 搜索关键词（姓名/身份证/手机）
   * @param {Object} params - 分页参数
   */
  search: async (keyword, params = {}) => {
    const qs = new URLSearchParams({ keyword, ...params }).toString();
    const res = await fetch(`${API}/employees/search?${qs}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 获取人员详情
   * @param {number} id - 人员ID
   */
  get: async (id) => {
    const res = await fetch(`${API}/employees/${id}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 更新人员信息
   * @param {number} id - 人员ID
   * @param {Object} data - 更新数据
   */
  update: async (id, data) => {
    const res = await fetch(`${API}/employees/${id}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(data),
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 更新人员状态
   * @param {number} id - 人员ID
   * @param {string} status - 新状态：在职/离职
   * @param {string} leaveDate - 离职日期（可选）
   */
  updateStatus: async (id, status, leaveDate = null) => {
    const params = new URLSearchParams({ status });
    if (leaveDate) params.append('leave_date', leaveDate);
    
    const res = await fetch(`${API}/employees/${id}/update_status?${params}`, {
      method: 'POST',
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 从Excel导入人员
   * @param {File} file - Excel文件
   */
  import: async (file) => {
    const fd = new FormData();
    fd.append('file', file);
    
    const res = await fetch(`${API}/employees/import`, {
      method: 'POST',
      body: fd,
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 获取人员工资历史
   * @param {number} id - 人员ID
   */
  getSalaryHistory: async (id) => {
    const res = await fetch(`${API}/employees/${id}/salary_history`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 获取人员变更历史
   * @param {number} id - 人员ID
   */
  getChangeHistory: async (id) => {
    const res = await fetch(`${API}/employees/${id}/change_history`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  /**
   * 获取人员统计信息
   * @param {string} yearMonth - 统计月份（可选）
   */
  getStatistics: async (yearMonth = null) => {
    const params = yearMonth ? `?year_month=${yearMonth}` : '';
    const res = await fetch(`${API}/employees/statistics${params}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return res.json();
  },

  // 工具函数
  fmtCurrency,
};
