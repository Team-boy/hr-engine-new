"""Regression tests for 转顾问 channel handling."""
from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core import template_pipeline  # noqa: E402
from core.adapters import salary_template_adapter as adapter  # noqa: E402
from core.renderers import multi_channel_renderer  # noqa: E402


def _channel(name: str, mode: str, *, group: str = '', short: str = '',
             pay=None, invoice=None, request=None, detail=None,
             external=None, template: str = '', include_tax=None,
             aliases: list[str] | None = None) -> dict:
    return {
        '发薪地': name,
        '发薪方式': mode,
        '收款户名': f'{name}户名',
        '收款账号': '123456',
        '开户行': '测试银行',
        '打款截止': '15号',
        '月度服务费': 0,
        '月度残保金': 0,
        '备注': '',
        '别名': aliases or [],
        '合并组': group,
        '输出简称': short,
        '付款单模板': template,
        '生成付款单': pay,
        '生成开票单': invoice,
        '生成发放申请': request,
        '生成明细': detail,
        '包含个税': include_tax,
        '对外付款': external,
    }


def _salary(name: str, channel: str, real_pay: float = 1000, tax: float = 10) -> dict:
    return {
        '姓名': name,
        '身份证号': f'11010119900101{name}',
        '手机号': '',
        '银行卡号': '',
        '开户银行': '',
        '开户支行': '',
        '发薪地': channel,
        '行备注': '',
        '应发合计': real_pay + tax,
        '社保合计_公司': 0,
        '社保合计_个人': 0,
        '公积金合计_公司': 0,
        '公积金合计_个人': 0,
        '本月计税工资': real_pay + tax,
        '个税': tax,
        '实发合计': real_pay,
        '实发1': real_pay,
        '实发2金额': 0,
        '劳务费': 0,
    }


def _result_with(
    channels: list[dict],
    salaries: list[dict],
    client_info: dict | None = None,
) -> dict:
    ci = {
            '客户简称': 'UR',
            '客户全称': '测试客户',
            '服务周期': '202605',
            '服务费税率': 0,
            '转易优聘开票税率': 0,
            '转易优聘服务费单价': 0,
        }
    if client_info:
        ci.update(client_info)
    return template_pipeline.process({
        'client_info': ci,
        'channels': channels,
        'salaries': salaries,
        'specials': [],
        'warnings': [],
    })


def test_transfer_consultant_does_not_auto_merge_without_merge_group():
    channels = [
        _channel('顾问西安分', '转顾问'),
        _channel('顾问苏州分', '转顾问'),
    ]

    adapter._infer_channel_grouping(channels)

    assert [c['合并组'] for c in channels] == ['', '']
    assert [c['输出简称'] for c in channels] == ['顾问西安分', '顾问苏州分']
    assert all('_warning' not in c for c in channels)


def test_transfer_consultant_does_not_merge_when_group_points_to_channel_name():
    channels = [
        _channel('顾问西安分', '转顾问', group='顾问西安分', short='顾问西安分'),
        _channel('顾问苏州分', '转顾问', group='顾问西安分', short='顾问苏州分'),
    ]

    adapter._infer_channel_grouping(channels)
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分'), _salary('B', '顾问苏州分')],
    )

    assert [(g['key'], [ch['发薪地'] for ch, _ in g['channels']])
            for g in result['merged'] if g['mode'] == '转顾问'] == [
                ('顾问西安分', ['顾问西安分']),
                ('顾问苏州分', ['顾问苏州分']),
            ]


def test_transfer_consultant_splits_by_channel_without_merge_group_and_flags():
    channels = [
        _channel('顾问西安分', '转顾问', short='顾问西安分',
                 pay=True, invoice=False, request=True, detail=False),
        _channel('顾问苏州分', '转顾问', short='顾问苏州分',
                 pay=False, invoice=True, request=False, detail=True),
    ]
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分'), _salary('B', '顾问苏州分')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
            assert '顾问西安分-付款' in names
            assert '顾问西安分-发放' in names
            assert '顾问西安分-开票' not in names
            assert '顾问西安分-明细' not in names
            assert '顾问苏州分-开票' in names
            assert '顾问苏州分-明细' in names
            assert '顾问苏州分-付款' not in names
            assert '顾问苏州分-发放' not in names
            assert wb['顾问西安分-付款']['K8'].value == '账户名称：顾问西安分户名'
            assert wb['顾问苏州分-开票']['K8'].value == '账户名称：顾问苏州分户名'
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_transfer_consultant_payment_uses_configured_notice_template():
    channels = [
        _channel('顾问西安分', '转顾问', short='顾问西安分',
                 pay=True, invoice=False, request=False, detail=False,
                 template='转易优聘开票模板', aliases=['顾问西安别名']),
    ]
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            ws = wb['顾问西安分-付款']
            assert ws['E21'].value == '工资小计'
            assert ws['A2'].value == '顾问西安别名202605UR工资-付款'
            assert ws['G21'].value == 1
            assert ws['H21'].value == 1010
            assert ws['K8'].value == '账户名称：顾问西安分户名'
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_merged_transfer_consultant_keeps_group_totals_and_branch_payments():
    channels = [
        _channel('顾问西安分', '转顾问', group='池州转顾问', short='顾问西安分',
                 pay=True, invoice=True, request=True, detail=True,
                 template='转易优聘开票模板', aliases=['顾问西安别名']),
        _channel('顾问苏州分', '转顾问', group='池州转顾问', short='顾问苏州分',
                 pay=True, invoice=True, request=True, detail=True,
                 template='转易优聘开票模板', aliases=['顾问苏州别名']),
    ]
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分'), _salary('B', '顾问苏州分')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
            assert '池州转顾问-付款' in names
            assert '池州转顾问-开票' in names
            assert '顾问西安分-付款' in names
            assert '顾问苏州分-付款' in names
            assert '顾问西安分-发放' in names
            assert '顾问西安分-明细' in names
            assert '顾问苏州分-发放' in names
            assert '顾问苏州分-明细' in names
            assert wb['池州转顾问-付款']['C16'].value == '202605UR工资'
            assert wb['顾问西安分-付款']['E21'].value == '工资小计'
            assert wb['顾问苏州分-付款']['E21'].value == '工资小计'
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_include_tax_false_only_hides_tax_line_in_request_without_merging():
    channels = [
        _channel('山水落地发薪', '外付款', group='山水', short='山水',
                 pay=False, invoice=False, request=True, detail=False,
                 include_tax=False),
    ]
    result = _result_with(
        channels,
        [_salary('A', '山水落地发薪')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            ws = wb['对外付款-山水-发放']
            labels = [ws[f'C{row}'].value for row in range(16, 21)]
            amounts = [ws[f'H{row}'].value for row in range(16, 21)]
            assert '个税' not in labels
            assert amounts[0] == 1000
            assert 1010 not in amounts
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_include_tax_false_does_not_reduce_notice_payment_wage_subtotal():
    channels = [
        _channel('小友落地发薪', '外付款', group='小友', short='小友',
                 pay=True, invoice=False, request=False, detail=False,
                 template='转易优聘开票模板', include_tax=False),
    ]
    result = _result_with(
        channels,
        [_salary('A', '小友落地发薪')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            ws = wb['对外付款-小友-付款']
            assert ws['E21'].value == '工资小计'
            assert ws['H21'].value == 1010
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_transfer_consultant_merges_when_merge_group_is_explicit():
    channels = [
        _channel('顾问西安分', '转顾问', group='转顾问', short='顾问西安分',
                 pay=True, invoice=True, request=True, detail=True),
        _channel('顾问苏州分', '转顾问', group='转顾问', short='顾问苏州分',
                 pay=True, invoice=True, request=True, detail=True),
    ]
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分'), _salary('B', '顾问苏州分')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
        finally:
            wb.close()
        assert '转顾问-付款' in names
        assert '转顾问-开票' in names
        assert '顾问西安分-发放' in names
        assert '顾问西安分-明细' in names
        assert '顾问苏州分-发放' in names
        assert '顾问苏州分-明细' in names

        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            assert wb['转顾问-付款']['K8'].value == '账户名称：顾问西安分户名'
            assert wb['转顾问-开票']['K8'].value == '账户名称：顾问西安分户名'
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_output_flags_are_final_fallback_for_external_invoice_and_self_invoice():
    channels = [
        _channel('山水落地发薪', '外付款', group='山水落地发薪', short='山水',
                 pay=True, invoice=True, request=True, detail=True),
        _channel('池州创铭景宏服务外包有限公司', '自发', group='自发', short='池州',
                 pay=True, invoice=True, request=True, detail=True),
    ]
    result = _result_with(
        channels,
        [
            _salary('A', '山水落地发薪'),
            _salary('B', '池州创铭景宏服务外包有限公司'),
        ],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
        finally:
            wb.close()
        assert '对外付款-山水-付款' in names
        assert '对外付款-山水-发放' in names
        assert '对外付款-山水-明细' in names
        assert '对外付款-山水-开票' in names
        assert '池州-付款' in names
        assert '池州-发放' in names
        assert '池州-明细' in names
        assert '池州-开票' in names
        assert not any('生成开票单' in w and '已忽略' in w for w in result['warnings'])
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_external_payment_column_controls_sheet_name_prefix():
    channels = [
        _channel('小友落地发薪', '外付款', group='小友', short='小友',
                 pay=True, invoice=False, request=False, detail=True, external=True),
        _channel('山水落地发薪', '外付款', group='山水', short='山水',
                 pay=True, invoice=False, request=False, detail=True, external=False),
    ]
    result = _result_with(
        channels,
        [_salary('A', '小友落地发薪'), _salary('B', '山水落地发薪')],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
        finally:
            wb.close()
        assert '对外付款-小友-付款' in names
        assert '对外付款-小友-明细' in names
        assert '山水-付款' in names
        assert '山水-明细' in names
        assert '对外付款-山水-付款' not in names
        assert '对外付款-山水-明细' not in names
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_sheet_names_use_channel_short_name_and_external_prefix():
    channels = [
        _channel('小友落地发薪', '外付款', group='小友', short='小友',
                 pay=True, invoice=True, request=True, detail=True, external=True),
        _channel('池州创铭景宏服务外包有限公司', '自发', group='自发', short='池州',
                 pay=True, invoice=True, request=True, detail=True),
        _channel('顾问西安分', '转顾问', group='池州转顾问', short='顾问西安分',
                 pay=True, invoice=True, request=True, detail=True,
                 template='转易优聘开票模板'),
        _channel('顾问苏州分', '转顾问', group='池州转顾问', short='顾问苏州分',
                 pay=True, invoice=True, request=True, detail=True,
                 template='转易优聘开票模板'),
    ]
    result = _result_with(
        channels,
        [
            _salary('A', '小友落地发薪'),
            _salary('B', '池州创铭景宏服务外包有限公司'),
            _salary('C', '顾问西安分'),
            _salary('D', '顾问苏州分'),
        ],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
            assert '对外付款-小友-付款' in names
            assert '对外付款-小友-开票' in names
            assert '对外付款-小友-发放' in names
            assert '对外付款-小友-明细' in names
            assert '池州-付款' in names
            assert '池州-开票' in names
            assert '池州-发放' in names
            assert '池州-明细' in names
            assert '顾问西安分-付款' in names
            assert '顾问西安分-发放' in names
            assert '顾问西安分-明细' in names
            assert '顾问苏州分-付款' in names
            assert '顾问苏州分-发放' in names
            assert '顾问苏州分-明细' in names
            assert '池州转顾问-付款' in names
            assert '池州转顾问-开票' in names
            assert (
                wb['池州转顾问-付款']['A2'].value
                == '睿远人力资源顾问（上海）有限公司202605UR工资-付款'
            )
            assert (
                wb['池州转顾问-开票']['A2'].value
                == '睿远人力资源顾问（上海）有限公司202605UR工资-开票'
            )
            expected_recv = [
                '户名：睿远人力资源顾问（上海）有限公司',
                '银行账号：121938726710911',
                '开户行：招商银行上海长宁支行',
                '账号币种：   人民币',
            ]
            assert [wb['池州转顾问-付款'][cell].value for cell in ('K8', 'K9', 'K10', 'K11')] == expected_recv
            assert [wb['池州转顾问-开票'][cell].value for cell in ('K8', 'K9', 'K10', 'K11')] == expected_recv
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_internal_transfer_modes_default_to_branch_request_detail_only():
    channels = [
        _channel('上海易优聘人力资源有限公司西安分公司', '转易优聘', external=True),
        _channel('顾问苏州分公司', '转顾问', short='顾问苏州分公司', external=True),
    ]
    adapter._infer_channel_grouping(channels)
    result = _result_with(
        channels,
        [
            _salary('A', '上海易优聘人力资源有限公司西安分公司'),
            _salary('B', '顾问苏州分公司'),
        ],
        {'服务费税率': 0.06, '转易优聘服务费单价': 20},
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
        finally:
            wb.close()

        assert '转易优聘-付款' not in names
        assert '转易优聘-开票' not in names
        assert '西安-发放' in names
        assert '西安-明细' in names

        assert '顾问苏州分公司-付款' not in names
        assert '顾问苏州分公司-开票' not in names
        assert '顾问苏州分公司-发放' in names
        assert '顾问苏州分公司-明细' in names

        transfer_sheets = [n for n in names if '西安' in n or '顾问苏州' in n or '转易优聘' in n]
        assert not any(n.startswith('对外付款-') for n in transfer_sheets)
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_yiyoupin_group_uses_chizhou_first_line_and_yiyoupin_second_line():
    channels = [
        _channel('上海易优聘人力资源有限公司哈尔滨分公司', '转易优聘',
                 group='转易优聘', short='哈尔滨',
                 pay=True, invoice=True, request=True, detail=False,
                 aliases=['上海易优聘人力资源有限公司哈尔滨分公司']),
    ]
    result = _result_with(
        channels,
        [_salary('A', '上海易优聘人力资源有限公司哈尔滨分公司')],
        {'转易优聘服务费单价': 20},
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            for sheet, kind in [
                # 合并组级总单：A1 固定为池州（按用户最新需求）
                ('转易优聘-付款', '付款'),
                ('转易优聘-开票', '开票'),
            ]:
                assert wb[sheet]['A1'].value == '池州创铭景宏服务外包有限公司'
                assert wb[sheet]['A2'].value == f'上海易优聘人力资源有限公司202605UR工资-{kind}'
            # 分公司发放申请：A1 仍按 R7 规则一取发薪地原值
            assert wb['哈尔滨-发放']['A1'].value == '上海易优聘人力资源有限公司哈尔滨分公司'
            # 分公司 A2：使用该渠道自身别名（不再固定为"上海易优聘人力资源有限公司"）
            assert (
                wb['哈尔滨-发放']['A2'].value
                == '上海易优聘人力资源有限公司哈尔滨分公司202605UR工资-发放申请'
            )
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_form_first_line_uses_payroll_location_company_rule():
    channels = [
        _channel('上海易优聘人力资源有限公司西安分公司', '转易优聘',
                 request=True, detail=False, aliases=['易优聘西安别名']),
        _channel('顾问苏州分公司', '转顾问', short='顾问苏州分公司',
                 request=True, detail=False, aliases=['顾问苏州别名']),
        _channel('池州创铭景宏服务外包有限公司', '自发', group='自发', short='池州',
                 request=True, detail=False, aliases=['池州别名']),
    ]
    adapter._infer_channel_grouping(channels)
    result = _result_with(
        channels,
        [
            _salary('A', '上海易优聘人力资源有限公司西安分公司'),
            _salary('B', '顾问苏州分公司'),
            _salary('C', '池州创铭景宏服务外包有限公司'),
        ],
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            # R7.1：分公司分别按发薪地原值取 A1
            assert wb['西安-发放']['A1'].value == '上海易优聘人力资源有限公司西安分公司'
            # 顾问类规则二：A1 固定为睿远总公司
            assert wb['顾问苏州分公司-发放']['A1'].value == '睿远人力资源顾问（上海）有限公司'
            assert wb['池州-发放']['A1'].value == '池州创铭景宏服务外包有限公司'
            assert wb['西安-发放']['A2'].value == '易优聘西安别名202605UR工资-发放申请'
            assert wb['顾问苏州分公司-发放']['A2'].value == '顾问苏州别名202605UR工资-发放申请'
            assert wb['池州-发放']['A2'].value == '池州别名202605UR工资-发放申请'
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def test_internal_transfer_payment_and_invoice_do_not_add_tax_fee_when_explicitly_enabled():
    channels = [
        _channel('顾问西安分公司', '转顾问', group='转顾问', short='顾问西安分公司',
                 pay=True, invoice=True, request=False, detail=False, external=True,
                 aliases=['顾问总单别名']),
    ]
    result = _result_with(
        channels,
        [_salary('A', '顾问西安分公司')],
        {'服务费税率': 0.06, '转易优聘开票税率': 0.06, '转易优聘服务费单价': 20},
    )

    with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
        path = tmp.name
    try:
        multi_channel_renderer.render(result, path)
        wb = load_workbook(path, read_only=True, data_only=False)
        try:
            names = set(wb.sheetnames)
            assert '转顾问-付款' in names
            assert '转顾问-开票' in names
            assert '对外付款-转顾问-付款' not in names
            assert '对外付款-转顾问-开票' not in names

            pay_labels = [wb['转顾问-付款'][f'C{row}'].value for row in range(16, 21)]
            assert '税费' not in pay_labels
            assert wb['转顾问-付款']['A2'].value == '顾问总单别名202605UR工资-付款'
            assert wb['转顾问-开票']['A2'].value == '顾问总单别名202605UR工资-开票'
            assert wb['转顾问-开票']['H23'].value in (None, 0)
        finally:
            wb.close()
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass
