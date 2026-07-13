"""Regression tests for UR salary template header matching."""
from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.adapters import salary_template_adapter as adapter  # noqa: E402


HEADERS_49 = [
    '序号', '员工工号', '报税姓名', '应发合计',
    '养老\n（公司）', '医疗\n（公司）', '失业\n（公司）', '生育\n（公司）',
    '工伤\n（公司）', '重大医疗\n（公司）', '社保公司小计',
    '养老\n（个人）', '医疗\n（个人）', '失业\n（个人）', '重大医疗\n（个人）',
    '社保个人小计', '社保补缴（公司）', '社保补缴\n（个人）',
    '残保金\n（公司）', '其他\n（公司）', '社保合计\n（公司）',
    '社保合计\n（个人）', '社保合计', '公积金\n（公司）', '公积金\n（个人）',
    '补缴公积金\n（公司）', '补缴公积金\n（个人）',
    '公积金合计\n（公司）', '公积金合计\n（个人）', '公积金合计',
    '劳务费', '本月税前工资-计算个税列', '实际池州', '个税', '实发合计',
    '报税身份证号', '实发1-开户银行', '实发1-开户支行信息',
    '实发1-银行账号', '报税手机号', '实发2-父母实发津贴',
    '中文姓名\n-父母或家属信息', '身份证号码\n-父母或家属信息',
    '手机号码\n-父母或家属信息', '银行卡号\n-父母或家属信息',
    '开户支行\n-父母或家属信息', '实发1-员工本人', '发薪地', '备注',
]


def _save_shifted_template(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = '使用说明'
    ws['C22'] = '=本月计税工资 − 个税'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '紫朵'])
    ws.append(['默认发薪地', '池州创铭景宏服务外包有限公司'])
    ws.append(['默认劳务费', 17])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地 *', '发薪方式 *', '收款户名', '收款账号', '开户行', '打款截止',
        '月度服务费', '月度残保金', '备注', '别名', '合并组', '输出简称',
        '对外付款',
    ])
    ws.append([
        '池州创铭景宏服务外包有限公司', '自发', '', '', '', '15号',
        0, 0, '', '', '自发', '池州', '否',
    ])

    ws = wb.create_sheet('工资总表')
    ws.append(HEADERS_49)
    ws.append([
        15, '800000015', '张三', 10000, 600, 260, 25, 40, 20, 0, 945,
        300, 80, 12, 0, 392, 0, 0, 0, 0, 945, 392, 1337, 105, 105, 0,
        0, 105, 105, 210, 17, 9500, '=AH2+AI2', 108.07, 9391.93,
        '110101199001011234', '中国工商银行', '深圳华侨城支行',
        '6217986710000556791', '13800000000', 0, '', '', '', '', '',
        9391.93, '池州创铭景宏服务外包有限公司', '',
    ])

    ws = wb.create_sheet('专项')
    ws.append(['姓名', '身份证'])
    wb.save(path)


def test_salary_sheet_uses_header_names_when_columns_shift():
    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        _save_shifted_template(path)
        data = adapter.read(path)
        salary = data['salaries'][0]
        channel = data['channels'][0]

        assert salary['姓名'] == '张三'
        assert salary['身份证号'] == '110101199001011234'
        assert salary['开户银行'] == '中国工商银行'
        assert salary['开户支行'] == '深圳华侨城支行'
        assert salary['银行卡号'] == '6217986710000556791'
        assert salary['发薪地'] == '池州创铭景宏服务外包有限公司'
        assert salary['应发合计'] == 10000
        assert salary['本月计税工资'] == 9500
        assert salary['个税'] == 108.07
        assert channel['对外付款'] is False
        assert '使用说明!C22' not in '\n'.join(data['warnings'])
        assert not any('6217986710000556791' in w for w in data['warnings'])
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_salary_sheet_accepts_short_taxable_salary_header():
    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        wb = Workbook()
        wb.active.title = '使用说明'
        ws = wb.create_sheet('客户信息')
        ws.append(['字段', '值'])
        ws.append(['客户简称', 'UR'])
        ws = wb.create_sheet('发薪渠道')
        ws.append(['发薪地', '发薪方式'])
        ws.append(['安徽睿远', '自发'])
        ws = wb.create_sheet('工资总表')
        ws.append(['报税姓名', '报税身份证号', '本月工资税前', '个税', '实发合计', '发薪地'])
        ws.append(['张三', '110101199001011234', 8800, 100, 8700, '安徽睿远'])
        wb.save(path)

        data = adapter.read(path)
        salary = data['salaries'][0]
        assert salary['姓名'] == '张三'
        assert salary['本月计税工资'] == 8800
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


if __name__ == '__main__':
    test_salary_sheet_uses_header_names_when_columns_shift()
    test_salary_sheet_accepts_short_taxable_salary_header()
    print('ok')
