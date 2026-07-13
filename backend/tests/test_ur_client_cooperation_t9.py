from __future__ import annotations

import os
import sys
import tempfile

import pytest
from openpyxl import Workbook, load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)
ROOT = os.path.dirname(BACKEND)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_client_cooperation import URClientCooperationService  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_field_mapping import URFieldMappingVersionService  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402


def _build_salary_workbook(path: str, client_short: str = '柴门', pay_location='池州') -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', client_short])
    ws.append(['客户全称', f'{client_short}有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append([
        '池州', '自发', '池州创铭景宏服务外包有限公司',
        '12194678311010', '招行上海控江路支行', '', 0, 0, '',
    ])
    ws.append([
        '安徽睿远', '自发', '安徽睿远人力资源服务有限公司',
        '121939092410903', '招商银行长宁支行', '', 0, 0, '',
    ])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['张三', 'ID001', 10000, 500, 9500, pay_location])

    ws = wb.create_sheet('专项')
    ws.append(['姓名', '身份证', '子女教育', '赡养老人', '住房贷款利息', '住房租金', '继续教育', '婴幼儿', '累积扣除'])

    wb.save(path)


def _build_bad_cooperation_workbook(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append([
        '序号',
        '客户简称',
        '我司名称（付款单首页显示的表头和收款账户名）',
        '发薪地（现阶段）',
        '',
        '数据情况',
    ])
    ws.append([1, '重复客户', '测试公司A', '不存在发薪地', '未识别模式', ''])
    ws.append([2, '重复客户', '测试公司B', '池州', '', ''])
    wb.save(path)


def _build_field_mapping_workbook(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['标准A', '姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地'])
    ws.append(['标准B', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    wb.save(path)


def _build_cooperation_with_field_profile(path: str, profile: str = '标准A') -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append([
        '序号',
        '客户简称',
        '我司名称（付款单首页显示的表头和收款账户名）',
        '发薪地（现阶段）',
        '工资字段规范',
        '数据情况',
    ])
    ws.append([1, '字段客户', '安徽睿远人力资源服务有限公司', '安徽睿远', profile, ''])
    wb.save(path)


def _build_profile_salary_workbook(path: str, *, client_profile: str = '') -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '字段客户'])
    ws.append(['客户全称', '字段客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    if client_profile:
        ws.append(['工资字段规范', client_profile])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地'])
    ws.append(['张三', 'ID001', 12000, 300, 11700, '安徽睿远'])
    wb.save(path)


def test_t9_imports_client_cooperation_modes_and_validates_against_master():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db:
        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')

        service = URClientCooperationService(db)
        result = service.import_from_file(version_name='t9-cooperation', master_version_id=master['version_id'])
        modes = service.list_modes(result['version_id'])
        issues = service.list_validation_issues(result['version_id'])

        assert result['mode_count'] == 9
        assert result['validation_summary']['error_count'] == 0
        assert service.active_version()['id'] == result['version_id']

        by_client = {mode['client_short']: mode for mode in modes}
        assert by_client['柴门']['default_pay_location'] == '池州'
        assert by_client['极物']['external_payment_jiwu_enabled'] == 1
        assert by_client['UR门店']['external_payment_xiaoyou_enabled'] == 1
        assert by_client['UR门店']['external_payment_shanshui_enabled'] == 1
        assert by_client['UR门店']['yiyoupin_branch_enabled'] == 1
        assert by_client['UR门店']['consultant_branch_enabled'] == 1
        assert all(issue['severity'] != 'error' for issue in issues)


def test_t9_validation_detects_unknown_default_location_and_duplicate_client():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_bad_cooperation_workbook(tmp_xlsx.name)

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        service = URClientCooperationService(db)
        result = service.import_from_file(
            tmp_xlsx.name,
            version_name='bad-cooperation',
            master_version_id=master['version_id'],
        )
        issues = service.list_validation_issues(result['version_id'])
        codes = {issue['code'] for issue in issues}

        assert result['validation_summary']['error_count'] >= 2
        assert 'default_pay_location_not_in_master' in codes
        assert 'duplicate_client_short_conflict' in codes
        assert 'unknown_mode_option' in codes


def test_t9_imports_and_validates_salary_field_profile_binding():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_xlsx,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as cooperation_xlsx,
    ):
        _build_field_mapping_workbook(mapping_xlsx.name)
        _build_cooperation_with_field_profile(cooperation_xlsx.name, profile='标准A')

        db = URDB(tmp_db.name)
        URFieldMappingVersionService(db).import_from_file(mapping_xlsx.name, version_name='t9-field-mapping')
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        service = URClientCooperationService(db)
        result = service.import_from_file(
            cooperation_xlsx.name,
            version_name='profile-cooperation',
            master_version_id=master['version_id'],
        )
        modes = service.list_modes(result['version_id'])
        issues = service.list_validation_issues(result['version_id'])

        assert modes[0]['salary_field_profile'] == '标准A'
        assert result['validation_summary']['error_count'] == 0
        assert not any(issue['code'] == 'salary_field_profile_not_found' for issue in issues)


def test_t9_validation_warns_when_salary_field_profile_is_not_in_active_mapping():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_xlsx,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as cooperation_xlsx,
    ):
        _build_field_mapping_workbook(mapping_xlsx.name)
        _build_cooperation_with_field_profile(cooperation_xlsx.name, profile='不存在规范')

        db = URDB(tmp_db.name)
        URFieldMappingVersionService(db).import_from_file(mapping_xlsx.name, version_name='t9-field-mapping')
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        service = URClientCooperationService(db)
        result = service.import_from_file(
            cooperation_xlsx.name,
            version_name='bad-profile-cooperation',
            master_version_id=master['version_id'],
        )
        issues = service.list_validation_issues(result['version_id'])

        assert any(issue['code'] == 'salary_field_profile_not_found' for issue in issues)
        assert any('不存在规范' in issue['message'] for issue in issues)


def test_t9_batch_uses_cooperation_salary_field_profile_after_client_info_and_frontend():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_xlsx,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as cooperation_xlsx,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_xlsx,
    ):
        _build_field_mapping_workbook(mapping_xlsx.name)
        _build_cooperation_with_field_profile(cooperation_xlsx.name, profile='标准A')
        _build_profile_salary_workbook(salary_xlsx.name)

        db = URDB(tmp_db.name)
        field_mapping = URFieldMappingVersionService(db).import_from_file(mapping_xlsx.name, version_name='t9-field-mapping')
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        URClientCooperationService(db).import_from_file(
            cooperation_xlsx.name,
            version_name='profile-cooperation',
            master_version_id=master['version_id'],
        )

        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_xlsx.name,
            'profile-salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = processor.preview(batch['batch_id'])

        assert batch['field_profile']['selected'] == '标准A'
        assert batch['field_profile']['source'] == 'client_cooperation'
        assert batch['field_profile']['version_id'] == field_mapping['version_id']
        assert preview['summary']['field_profile_source'] == 'client_cooperation'
        assert preview['rows_preview'][0]['taxable_salary'] == 12000

        _build_profile_salary_workbook(salary_xlsx.name, client_profile='标准B')
        client_info_batch = processor.create_batch_from_file(
            salary_xlsx.name,
            'client-profile-salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        assert client_info_batch['field_profile']['selected'] == '标准B'
        assert client_info_batch['field_profile']['source'] == 'client_info'

        frontend_batch = processor.create_batch_from_file(
            salary_xlsx.name,
            'frontend-profile-salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
            field_profile='标准A',
        )
        assert frontend_batch['field_profile']['selected'] == '标准A'
        assert frontend_batch['field_profile']['source'] == 'frontend'


def test_t9_batch_binds_active_cooperation_mode_by_client_short():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='柴门')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        cooperation = URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])

        assert batch['cooperation_version_id'] == cooperation['version_id']
        assert batch['cooperation_mode_id']
        assert batch['cooperation_match_status'] == 'matched_by_client_short'
        assert preview['batch']['cooperation_version_id'] == cooperation['version_id']
        assert preview['cooperation_mode']['client_short'] == '柴门'
        assert preview['cooperation_mode']['company_display_name'] == '池州创铭景宏服务外包有限公司-柴门专用'
        assert preview['summary']['row_count'] == 1
        assert preview['summary']['issue_error_count'] == 0
        assert preview['rows_preview'][0]['pay_location_match_status'] == 'matched'
        assert '柴门' in preview['rows_preview'][0]['account_type']
        assert preview['rows_preview'][0]['pay_location_candidate_count'] == 5


def test_t9_cooperation_default_location_fills_missing_salary_location():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='柴门', pay_location=None)

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])
        row = preview['rows_preview'][0]
        issue_codes = {issue['code'] for issue in preview['issues']}

        assert batch['status'] == 'parsed'
        assert row['pay_location_raw'] == '池州'
        assert row['pay_location_input_source'] == 'client_cooperation'
        assert '柴门' in row['account_type']
        assert 'pay_location_defaulted_from_cooperation' in issue_codes
        assert preview['summary']['issue_error_count'] == 0


def test_t9_special_account_selection_uses_client_keyword_for_jiwu():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='极物', pay_location='安徽睿远')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])
        row = preview['rows_preview'][0]

        assert batch['status'] == 'parsed'
        assert row['pay_location_match_status'] == 'matched'
        assert row['pay_location_candidate_count'] == 2
        assert '极物' in row['account_type']
        assert '专用账户' in row['pay_location_match_message']


def test_t9_normal_cooperation_client_uses_general_account_for_duplicate_location():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='UR门店', pay_location='池州')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = processor.preview(batch['batch_id'])
        row = preview['rows_preview'][0]
        issue_codes = {issue['code'] for issue in preview['issues']}

        assert batch['status'] == 'parsed'
        assert row['pay_location_match_status'] == 'matched'
        assert row['pay_location_candidate_count'] == 1
        assert row['bank_account'] == '12194678311010'
        assert row['account_type'] == '一般户'
        assert row['applicability'] == '全客户适用'
        assert 'pay_location_resolved_by_general_account' not in issue_codes
        assert preview['summary']['generation_blocked'] is False
        assert preview['summary']['candidate_account_rows'] == 0
        assert preview['summary']['general_account_resolution_count'] == 0
        assert preview['summary']['cooperation_match_status'] == 'matched_by_client_short'
        assert preview['summary']['cooperation_client_short'] == 'UR门店'

        processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        home_item = next(item for item in plan['items'] if item['document_type'] == 'payment_notice_home')
        assert home_item['payee_account'] == '12194678311010'
        assert home_item['payee_account_type'] == '一般户'
        assert home_item['cooperation_display_name'] == '池州创铭景宏服务外包有限公司'


def test_t9_unmatched_client_with_duplicate_location_errors_and_blocks_output():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='未知客户', pay_location='池州创铭景宏服务外包有限公司落地发薪')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        cooperation = URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])
        issue_codes = {issue['code'] for issue in preview['issues']}

        assert batch['cooperation_version_id'] == cooperation['version_id']
        assert batch['cooperation_mode_id'] is None
        assert batch['cooperation_match_status'] == 'unmatched'
        assert 'cooperation_mode_unmatched' in issue_codes
        assert 'ambiguous_pay_location' in issue_codes
        assert preview['summary']['generation_blocked'] is True
        assert preview['summary']['blocking_issue_count'] == 1
        assert preview['summary']['blocking_issue_codes'] == ['ambiguous_pay_location']
        assert preview['summary']['cooperation_match_status'] == 'unmatched'
        assert preview['summary']['issue_error_count'] == 1
        assert preview['rows_preview'][0]['row_status'] == 'error'

        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        assert plan['item_count'] >= 4

        with pytest.raises(ValueError, match='发薪地/账户匹配错误'):
            URTemplateRenderer(db).render_batch(batch['batch_id'])


def test_t9_dedicated_short_name_direct_match_and_mismatch_blocking():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as dedicated_xlsx, tempfile.NamedTemporaryFile(suffix='.xlsx') as mismatch_xlsx:
        _build_salary_workbook(dedicated_xlsx.name, client_short='柴门', pay_location='池州-柴门专用')
        _build_salary_workbook(mismatch_xlsx.name, client_short='UR门店', pay_location='池州-柴门专用')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        processor = URBatchProcessor(db)

        dedicated = processor.create_batch_from_file(
            dedicated_xlsx.name,
            'dedicated.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        dedicated_preview = processor.preview(dedicated['batch_id'])
        dedicated_row = dedicated_preview['rows_preview'][0]
        assert dedicated_preview['summary']['generation_blocked'] is False
        assert dedicated_row['pay_location_match_status'] == 'matched'
        assert dedicated_row['pay_location_candidate_count'] == 1
        assert dedicated_row['bank_account'] == '121946783110002'
        assert '柴门' in dedicated_row['account_type']

        mismatch = processor.create_batch_from_file(
            mismatch_xlsx.name,
            'mismatch.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        mismatch_preview = processor.preview(mismatch['batch_id'])
        mismatch_codes = {issue['code'] for issue in mismatch_preview['issues']}
        assert mismatch_preview['summary']['generation_blocked'] is True
        assert 'dedicated_account_client_mismatch' in mismatch_codes
        assert mismatch_preview['rows_preview'][0]['pay_location_match_status'] == 'dedicated_account_client_mismatch'


def test_t9_document_plan_and_output_use_account_snapshot_and_cooperation_display_name():
    generated_paths: list[str] = []
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_salary_workbook(tmp_xlsx.name, client_short='柴门', pay_location='池州')

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='t9-master')
        cooperation = URClientCooperationService(db).import_from_file(
            version_name='t9-cooperation',
            master_version_id=master['version_id'],
        )
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            tmp_xlsx.name,
            't9-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        persisted_plan = URDocumentPlanner(db).get_plan(batch['batch_id'])

        home_item = next(item for item in plan['items'] if item['document_type'] == 'payment_notice_home')
        assert home_item['master_version_id'] == master['version_id']
        assert home_item['cooperation_version_id'] == cooperation['version_id']
        assert home_item['cooperation_mode_id'] == batch['cooperation_mode_id']
        assert home_item['cooperation_display_name'] == '池州创铭景宏服务外包有限公司-柴门专用'
        assert home_item['payee_name'] == '池州创铭景宏服务外包有限公司'
        assert home_item['payee_account'] == '121946783110002'
        assert '柴门' in home_item['payee_account_type']
        assert home_item['payee_applicability'] == '柴门专用'
        assert home_item['pay_location_input_sources'] == ['salary_row']
        assert home_item['account_snapshot'][0]['bank_account'] == '121946783110002'

        persisted_home = next(item for item in persisted_plan['items'] if item['document_type'] == 'payment_notice_home')
        assert persisted_home['payee_account_type'] == home_item['payee_account_type']
        assert persisted_home['cooperation_display_name'] == home_item['cooperation_display_name']
        assert 'salary_row' in persisted_home['pay_location_input_sources']
        assert '121946783110002' in persisted_home['account_snapshot_json']

        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        generated_paths.append(output['output_path'])
        wb = load_workbook(output['output_path'], data_only=True)
        try:
            ws = wb['付款通知']
            assert ws['A1'].value == '池州创铭景宏服务外包有限公司-柴门专用'
            assert ws['K8'].value == '户名：池州创铭景宏服务外包有限公司'
            assert ws['K9'].value == '银行账号：121946783110002'
            assert ws['K10'].value == '开户行：招行上海漕河泾支行'
        finally:
            wb.close()

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)
