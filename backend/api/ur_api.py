"""UR 版本新流程接口：主数据、批次解析、DocumentPlan。"""
from __future__ import annotations

from fastapi import APIRouter, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse

from core.salary_field_mapping import SalaryFieldMappingService
from core.ur_acceptance_runner import URAcceptanceRunner
from core.ur_batch_processor import URBatchProcessor
from core.ur_client_cooperation import URClientCooperationService
from core.ur_document_planner import URDocumentPlanner
from core.ur_field_mapping import URFieldMappingVersionService
from core.ur_master_data import URMasterDataService
from core.ur_template_renderer import URTemplateRenderer
from core.ur_template_versions import URTemplateVersionService

router = APIRouter(prefix='/api/ur', tags=['ur'])


def _handle_error(exc: Exception, status_code: int = 400):
    raise HTTPException(status_code=status_code, detail=str(exc))


@router.post('/master-data/import')
async def import_master_data(version_name: str = Form(None)):
    """从 docs/ 下默认两份发薪地统计表导入主数据。"""
    try:
        return {
            'status': 'success',
            **URMasterDataService().import_from_files(version_name=version_name),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/master-data/versions')
async def list_master_versions():
    return {'versions': URMasterDataService().list_versions()}


@router.post('/master-data/versions/{version_id}/activate')
async def activate_master_version(version_id: int):
    try:
        return {
            'status': 'success',
            **URMasterDataService().activate_version(version_id),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/master-data/versions/{version_id}/validate')
async def validate_master_version(version_id: int):
    try:
        return URMasterDataService().validate_version(version_id, persist=True)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/master-data/versions/{version_id}/issues')
async def list_master_version_issues(version_id: int):
    return {'issues': URMasterDataService().list_validation_issues(version_id)}


@router.get('/pay-locations')
async def list_pay_locations(version_id: int = Query(None)):
    return {'locations': URMasterDataService().list_locations(version_id)}


@router.post('/client-cooperation/import')
async def import_client_cooperation(
    version_name: str = Form(None),
    master_version_id: int = Form(None),
):
    """从 data/templates/ 下默认客户合作模式表导入客户级规则。"""
    try:
        return {
            'status': 'success',
            **URClientCooperationService().import_from_file(
                version_name=version_name,
                master_version_id=master_version_id,
            ),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/client-cooperation/versions')
async def list_client_cooperation_versions():
    return {'versions': URClientCooperationService().list_versions()}


@router.post('/client-cooperation/versions/{version_id}/activate')
async def activate_client_cooperation_version(
    version_id: int,
    master_version_id: int = Form(None),
):
    try:
        return {
            'status': 'success',
            **URClientCooperationService().activate_version(
                version_id,
                master_version_id=master_version_id,
            ),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/client-cooperation/versions/{version_id}/validate')
async def validate_client_cooperation_version(
    version_id: int,
    master_version_id: int = Form(None),
):
    try:
        return URClientCooperationService().validate_version(
            version_id,
            persist=True,
            master_version_id=master_version_id,
        )
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/client-cooperation/versions/{version_id}/issues')
async def list_client_cooperation_version_issues(version_id: int):
    return {'issues': URClientCooperationService().list_validation_issues(version_id)}


@router.get('/client-cooperation/modes')
async def list_client_cooperation_modes(version_id: int = Query(None)):
    return {'modes': URClientCooperationService().list_modes(version_id)}


@router.get('/template-versions')
async def list_template_versions():
    service = URTemplateVersionService()
    service.ensure_active_default()
    return {'versions': service.list_versions()}


@router.post('/template-versions/refresh')
async def refresh_template_version(version_name: str = Form(None)):
    try:
        return {
            'status': 'success',
            **URTemplateVersionService().register_template(version_name=version_name, activate=True),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.post('/template-versions/{version_id}/activate')
async def activate_template_version(version_id: int):
    try:
        return {
            'status': 'success',
            'version': URTemplateVersionService().activate_version(version_id),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/batches')
async def list_batches(limit: int = Query(20, ge=1, le=100)):
    return {'batches': URBatchProcessor().list_batches(limit=limit)}


@router.post('/batches')
async def create_batch(
    file: UploadFile = File(...),
    calculation_mode: str = Form('passthrough'),
    master_version_id: int = Form(None),
    field_profile: str = Form(None),
):
    """上传 UR 工资表，完成解析、主数据匹配和基础校验。"""
    processor = URBatchProcessor()
    try:
        save_path = processor.save_upload(file.file, file.filename or '')
        return {
            'status': 'success',
            **processor.create_batch_from_file(
                save_path,
                file.filename or '',
                calculation_mode=calculation_mode,
                master_version_id=master_version_id,
                field_profile=field_profile,
            ),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/field-profiles')
async def list_field_profiles():
    return {'profiles': SalaryFieldMappingService().list_profiles()}


@router.post('/field-mapping/import')
async def import_field_mapping(version_name: str = Form(None)):
    """从 docs/规范字段.xlsx 导入工资字段规范版本。"""
    try:
        return {
            'status': 'success',
            **URFieldMappingVersionService().import_from_file(version_name=version_name),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/field-mapping/versions')
async def list_field_mapping_versions():
    return {'versions': URFieldMappingVersionService().list_versions()}


@router.post('/field-mapping/versions/{version_id}/activate')
async def activate_field_mapping_version(version_id: int):
    try:
        return {
            'status': 'success',
            **URFieldMappingVersionService().activate_version(version_id),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/field-mapping/versions/{version_id}/validate')
async def validate_field_mapping_version(version_id: int):
    try:
        return URFieldMappingVersionService().validate_version(version_id, persist=True)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/field-mapping/versions/{version_id}/issues')
async def list_field_mapping_version_issues(version_id: int):
    return {'issues': URFieldMappingVersionService().list_validation_issues(version_id)}


@router.get('/batches/{batch_id}')
async def get_batch(batch_id: int):
    try:
        return URBatchProcessor().get_batch(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/batches/{batch_id}/preview')
async def preview_batch(batch_id: int):
    try:
        return URBatchProcessor().preview(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/batches/{batch_id}/reparse')
async def reparse_batch(batch_id: int, field_profile: str = Form(None)):
    try:
        return {
            'status': 'success',
            **URBatchProcessor().reparse_batch(batch_id, field_profile=field_profile),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/batches/{batch_id}/calculate')
async def calculate_batch(batch_id: int):
    try:
        return {
            'status': 'success',
            **URBatchProcessor().calculate_batch(batch_id),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/batches/{batch_id}/tax-results')
async def get_tax_results(batch_id: int):
    try:
        return URBatchProcessor().tax_results(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/batches/{batch_id}/document-plan')
async def build_document_plan(batch_id: int):
    try:
        return {
            'status': 'success',
            **URDocumentPlanner().build_plan(batch_id, persist=True),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/batches/{batch_id}/document-plan')
async def get_document_plan(batch_id: int):
    return URDocumentPlanner().get_plan(batch_id)


@router.post('/batches/{batch_id}/outputs')
async def generate_output(batch_id: int):
    try:
        return {
            'status': 'success',
            **URTemplateRenderer().render_batch(batch_id),
        }
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc)


@router.get('/batches/{batch_id}/outputs')
async def list_outputs(batch_id: int):
    try:
        return URTemplateRenderer().list_outputs(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/batches/{batch_id}/output-validation')
async def get_output_validation(batch_id: int):
    try:
        return URAcceptanceRunner().latest_validation(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.post('/batches/{batch_id}/validate-output')
async def validate_output(batch_id: int):
    try:
        return URAcceptanceRunner().validate_latest_output(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)


@router.get('/batches/{batch_id}/outputs/latest/download')
async def download_latest_output(batch_id: int):
    try:
        output = URAcceptanceRunner().latest_output(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)

    if output.get('status') == 'validation_failed' or output.get('validation_status') == 'failed':
        raise HTTPException(status_code=409, detail='输出验收未通过，禁止下载正式文件')

    return _output_file_response(output)


@router.get('/batches/{batch_id}/outputs/latest/debug-download')
async def download_latest_debug_output(batch_id: int):
    try:
        output = URAcceptanceRunner().latest_output(batch_id)
    except Exception as exc:  # noqa: BLE001
        _handle_error(exc, status_code=404)
    return _output_file_response(output)


def _output_file_response(output: dict):
    path = output.get('output_path')
    if not path:
        raise HTTPException(status_code=404, detail='输出文件路径为空')
    from pathlib import Path
    output_path = Path(path)
    if not output_path.exists():
        raise HTTPException(status_code=404, detail='输出文件不存在')
    return FileResponse(
        output_path,
        filename=output.get('filename') or output_path.name,
        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
