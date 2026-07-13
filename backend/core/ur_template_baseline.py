"""UR output template baseline extracted from the customer workbook."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries


EXPECTED_SHEET_ORDER = [
    '各类简称汇总',
    '首页-付款通知模板',
    '对外付款-付款模板',
    '转我司公司B-总付款模板',
    '转我司公司B-总开票模板',
    '我司B转B1-付款模板',
    '发放申请模板统一使用',
]

DOCUMENT_TEMPLATE_SHEETS = {
    'payment_notice_home': '首页-付款通知模板',
    'external_payment': '对外付款-付款模板',
    'internal_payment_total': '转我司公司B-总付款模板',
    'invoice_total': '转我司公司B-总开票模板',
    'internal_payment_split': '我司B转B1-付款模板',
    'dispatch_request': '发放申请模板统一使用',
}

EXPECTED_HEADER_CELLS = {
    '首页-付款通知模板': {
        'B15': '序号',
        'C15': '开票内容',
        'D15': '费用列项',
        'E15': '费用明细',
        'F15': '月份',
        'G15': '人次',
        'H15': '金额',
        'I15': '备注',
    },
    '对外付款-付款模板': {
        'B15': '序号',
        'C15': '费用明细',
        'E15': '人次',
        'H15': '支付金额',
        'I15': '备注',
    },
    '转我司公司B-总付款模板': {
        'B15': '序号',
        'C15': '开票内容',
        'D15': '费用列项',
        'E15': '费用明细',
        'G15': '人次',
        'H15': '金额',
        'I15': '备注',
    },
    '转我司公司B-总开票模板': {
        'B15': '序号',
        'C15': '开票内容',
        'D15': '费用列项',
        'E15': '费用明细',
        'G15': '人次',
        'H15': '金额',
        'I15': '备注',
    },
    '我司B转B1-付款模板': {
        'B15': '序号',
        'C15': '开票内容',
        'D15': '费用列项',
        'E15': '费用明细',
        'G15': '人次',
        'H15': '金额',
        'I15': '备注',
    },
    '发放申请模板统一使用': {
        'B15': '序号',
        'C15': '费用明细',
        'E15': '人次',
        'G15': '支付金额',
        'H15': '备注',
    },
}

EXPECTED_KEY_CELLS = {
    '首页-付款通知模板': {
        'A1': '（我司名称A）',
        'A2': '客户+账单月 付款通知单',
        'M4': '服务周期：',
        'N4': '账单月',
        'E23': '工资小计',
        'E25': '服务费',
        'E26': '税费',
        'F26': '税费',
        'B27': '合计:',
        'B29': '实付金额：',
        'B30': '开票金额:',
    },
    '对外付款-付款模板': {
        'A1': '（我司名称A）',
        'A2': '客户+账单月-对外1发薪   付款单',
        'M4': '申请日期',
        'C21': '付款合计',
    },
    '转我司公司B-总付款模板': {
        'A1': '（我司名称B）',
        'A2': '我司名称A   客户+账单月 付款',
        'M4': '服务周期：',
        'N4': '账单月',
        'E19': '工资小计',
        'E21': '服务费',
        'E22': '税费',
        'F22': '税费',
        'B23': '合计:',
        'B24': '实付金额：',
        'B25': '开票金额:',
    },
    '转我司公司B-总开票模板': {
        'A1': '（我司名称B）',
        'A2': '我司名称A   客户+账单月 开票',
        'M4': '服务周期：',
        'N4': '账单月',
        'E19': '工资小计',
        'I19': '实发+个税',
        'E21': '服务费',
        'E22': '税费',
        'F22': '税费',
        'B23': '合计:',
        'B24': '实付金额：',
        'B25': '开票金额:',
    },
    '我司B转B1-付款模板': {
        'A1': '（我司名称B1）',
        'A2': '我司名称B  客户+账单月 （付款）',
        'M4': '服务周期：',
        'N4': '账单月',
        'E19': '工资小计',
        'E21': '服务费',
        'E22': '税费',
        'F22': '税费',
        'B23': '合计:',
        'B24': '实付金额：',
        'B25': '开票金额:',
    },
    '发放申请模板统一使用': {
        'A1': '我司发薪公司名称',
        'A2': '客户+账单月   发放申请',
        'L4': '申请日期',
        'C21': '合计',
    },
}

EXPECTED_FORMULA_CELLS = {
    '首页-付款通知模板': {
        'F8': '=H30',
        'F9': '=F8',
        'H26': '=ROUND(SUM(H16:H25)*G26,2)',
        'H27': '=SUM(H16:H26)',
        'H29': '=SUM(H27:H28)',
        'H30': '=H29',
    },
    '对外付款-付款模板': {
        'N4': '=TODAY()',
        'D8': '=H21',
        'D9': '=D8',
        'H16': '=[1]小友发放明细!AI101',
        'H17': '=[1]小友发放明细!AH101',
        'E21': '=SUM(E16:E17)',
        'H21': '=SUM(H16:H20)',
    },
    '转我司公司B-总付款模板': {
        'F8': '=H25',
        'F9': '=F8',
        'H19': "='转我司公司B-总开票模板'!H19",
        'H20': "='转我司公司B-总开票模板'!H20",
        'H21': "='转我司公司B-总开票模板'!H21",
        'H22': '=ROUND(SUM(H16:H21)*G22,2)',
        'H23': '=SUM(H16:H22)',
        'H24': '=H23',
        'H25': '=H24',
    },
    '转我司公司B-总开票模板': {
        'F8': '=H25',
        'F9': '=F8',
        'H22': '=ROUND(SUM(H16:H21)*G22,2)',
        'H23': '=SUM(H16:H22)',
        'H24': '=H23',
        'H25': '=H24',
    },
    '我司B转B1-付款模板': {
        'F8': '=H25',
        'F9': '=F8',
        'H16': "='转我司公司B-总开票模板'!H16",
        'H17': "='转我司公司B-总开票模板'!H17",
        'H18': "='转我司公司B-总开票模板'!H18",
        'H19': "='转我司公司B-总开票模板'!H19",
        'H20': "='转我司公司B-总开票模板'!H20",
        'H21': "='转我司公司B-总开票模板'!H21",
        'H22': '=ROUND(SUM(H16:H21)*G22,2)',
        'H23': '=SUM(H16:H22)',
        'H24': '=H23',
        'H25': '=H24',
    },
    '发放申请模板统一使用': {
        'M4': '=TODAY()',
        'D8': '=G21',
        'D9': '=D8',
        'E21': '=SUM(E16:E17)',
        'G21': '=SUM(G16:G17)',
    },
}


def extract_template_baseline(template_path: str | Path) -> dict[str, Any]:
    path = Path(template_path)
    wb = load_workbook(path, data_only=False)
    try:
        sheets: dict[str, dict[str, Any]] = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            formula_cells = {}
            for row in ws.iter_rows():
                for cell in row:
                    value = cell.value
                    if isinstance(value, str) and value.startswith('='):
                        formula_cells[cell.coordinate] = value
            sheets[sheet_name] = {
                'max_row': ws.max_row,
                'max_column': ws.max_column,
                'header_cells': _read_expected_cells(ws, EXPECTED_HEADER_CELLS.get(sheet_name, {})),
                'key_cells': _read_expected_cells(ws, EXPECTED_KEY_CELLS.get(sheet_name, {})),
                'formula_cells': formula_cells,
                'merged_ranges': [str(rng) for rng in ws.merged_cells.ranges],
            }

        return {
            'template_path': str(path),
            'sheet_order': list(wb.sheetnames),
            'template_sheets': dict(DOCUMENT_TEMPLATE_SHEETS),
            'sheets': sheets,
        }
    finally:
        wb.close()


def validate_template_baseline(template_path: str | Path) -> list[dict[str, Any]]:
    path = Path(template_path)
    issues: list[dict[str, Any]] = []
    if not path.exists():
        return [{
            'severity': 'error',
            'code': 'template_file_missing',
            'message': f'模板文件不存在：{path}',
        }]

    baseline = extract_template_baseline(path)
    sheet_order = baseline['sheet_order']
    if sheet_order != EXPECTED_SHEET_ORDER:
        issues.append({
            'severity': 'error',
            'code': 'sheet_order_mismatch',
            'message': '模板 sheet 顺序与当前基准不一致',
            'expected': EXPECTED_SHEET_ORDER,
            'actual': sheet_order,
        })

    for sheet_name in EXPECTED_SHEET_ORDER:
        if sheet_name not in sheet_order:
            issues.append({
                'severity': 'error',
                'code': 'sheet_missing',
                'sheet': sheet_name,
                'message': f'缺少模板 sheet：{sheet_name}',
            })

    for group, expected_by_sheet in (
        ('header_cell_mismatch', EXPECTED_HEADER_CELLS),
        ('key_cell_mismatch', EXPECTED_KEY_CELLS),
        ('formula_cell_mismatch', EXPECTED_FORMULA_CELLS),
    ):
        for sheet_name, cells in expected_by_sheet.items():
            if sheet_name not in sheet_order:
                continue
            actual_cells = baseline['sheets'][sheet_name]
            actual_group = (
                actual_cells['formula_cells']
                if group == 'formula_cell_mismatch'
                else actual_cells['header_cells'] | actual_cells['key_cells']
            )
            for coord, expected in cells.items():
                actual = actual_group.get(coord)
                if actual != expected:
                    issues.append({
                        'severity': 'error',
                        'code': group,
                        'sheet': sheet_name,
                        'cell': coord,
                        'message': f'{sheet_name}!{coord} 与当前模板基准不一致',
                        'expected': expected,
                        'actual': actual,
                    })

    return issues


def _read_expected_cells(ws, expected: dict[str, str]) -> dict[str, Any]:
    return {coord: ws[coord].value for coord in expected}


def validate_rendered_form_fidelity(
    rendered_path: str | Path,
    template_path: str | Path,
    sheet_mappings: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Validate rendered output sheets against customer template regions.

    `editable_cells` are cells where the renderer is expected to write business
    data. Their style is still validated, but their value/formula is not.
    """
    issues: list[dict[str, Any]] = []
    rendered = Path(rendered_path)
    template = Path(template_path)
    if not rendered.exists():
        return [{
            'severity': 'error',
            'code': 'rendered_file_missing',
            'message': f'输出文件不存在：{rendered}',
        }]
    if not template.exists():
        return [{
            'severity': 'error',
            'code': 'template_file_missing',
            'message': f'模板文件不存在：{template}',
        }]

    rendered_wb = load_workbook(rendered, data_only=False)
    template_wb = load_workbook(template, data_only=False)
    try:
        for mapping in sheet_mappings:
            output_sheet = str(mapping.get('output_sheet') or '')
            template_sheet = str(mapping.get('template_sheet') or '')
            region = str(mapping.get('region') or '')
            editable = {str(cell).upper() for cell in mapping.get('editable_cells') or []}

            if output_sheet not in rendered_wb.sheetnames:
                issues.append(_fidelity_issue('sheet_missing', output_sheet, '', f'输出缺少 sheet：{output_sheet}'))
                continue
            if template_sheet not in template_wb.sheetnames:
                issues.append(_fidelity_issue('template_sheet_missing', output_sheet, '', f'模板缺少 sheet：{template_sheet}'))
                continue
            if not region:
                issues.append(_fidelity_issue('region_missing', output_sheet, '', '未指定模板保真校验区域'))
                continue

            output_ws = rendered_wb[output_sheet]
            template_ws = template_wb[template_sheet]
            min_col, min_row, max_col, max_row = range_boundaries(region)

            _validate_region_dimensions(
                issues,
                output_ws,
                template_ws,
                output_sheet,
                template_sheet,
                min_col,
                min_row,
                max_col,
                max_row,
            )
            _validate_region_merged_ranges(
                issues,
                output_ws,
                template_ws,
                output_sheet,
                template_sheet,
                min_col,
                min_row,
                max_col,
                max_row,
            )
            _validate_region_cells(
                issues,
                output_ws,
                template_ws,
                output_sheet,
                template_sheet,
                min_col,
                min_row,
                max_col,
                max_row,
                editable,
            )
    finally:
        rendered_wb.close()
        template_wb.close()
    return issues


def _validate_region_dimensions(
    issues: list[dict[str, Any]],
    output_ws,
    template_ws,
    output_sheet: str,
    template_sheet: str,
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
) -> None:
    for col in range(min_col, max_col + 1):
        letter = get_column_letter(col)
        actual = output_ws.column_dimensions[letter].width
        expected = template_ws.column_dimensions[letter].width
        if actual != expected:
            issues.append(_fidelity_issue(
                'column_width_mismatch',
                output_sheet,
                letter,
                f'{output_sheet}!{letter} 列宽与模板 {template_sheet}!{letter} 不一致',
                expected,
                actual,
            ))
    for row in range(min_row, max_row + 1):
        actual = output_ws.row_dimensions[row].height
        expected = template_ws.row_dimensions[row].height
        if actual != expected:
            issues.append(_fidelity_issue(
                'row_height_mismatch',
                output_sheet,
                str(row),
                f'{output_sheet}!{row} 行高与模板 {template_sheet}!{row} 不一致',
                expected,
                actual,
            ))


def _validate_region_merged_ranges(
    issues: list[dict[str, Any]],
    output_ws,
    template_ws,
    output_sheet: str,
    template_sheet: str,
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
) -> None:
    expected = _merged_ranges_in_region(template_ws, min_col, min_row, max_col, max_row)
    actual = _merged_ranges_in_region(output_ws, min_col, min_row, max_col, max_row)
    if actual != expected:
        issues.append(_fidelity_issue(
            'merged_range_mismatch',
            output_sheet,
            '',
            f'{output_sheet} 合并单元格与模板 {template_sheet} 不一致',
            expected,
            actual,
        ))


def _validate_region_cells(
    issues: list[dict[str, Any]],
    output_ws,
    template_ws,
    output_sheet: str,
    template_sheet: str,
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
    editable: set[str],
) -> None:
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            coord = f'{get_column_letter(col)}{row}'
            actual_cell = output_ws.cell(row=row, column=col)
            expected_cell = template_ws.cell(row=row, column=col)

            actual_style = _cell_style_signature(actual_cell)
            expected_style = _cell_style_signature(expected_cell)
            if actual_style != expected_style:
                issues.append(_fidelity_issue(
                    'cell_style_mismatch',
                    output_sheet,
                    coord,
                    f'{output_sheet}!{coord} 样式与模板 {template_sheet}!{coord} 不一致',
                    expected_style,
                    actual_style,
                ))

            if coord.upper() in editable:
                continue
            actual_value = actual_cell.value
            expected_value = expected_cell.value
            if actual_value != expected_value:
                code = 'formula_mismatch' if _is_formula(expected_value) else 'cell_value_mismatch'
                issues.append(_fidelity_issue(
                    code,
                    output_sheet,
                    coord,
                    f'{output_sheet}!{coord} 内容与模板 {template_sheet}!{coord} 不一致',
                    expected_value,
                    actual_value,
                ))


def _merged_ranges_in_region(ws, min_col: int, min_row: int, max_col: int, max_row: int) -> list[str]:
    ranges = []
    for merged in ws.merged_cells.ranges:
        m_min_col, m_min_row, m_max_col, m_max_row = range_boundaries(str(merged))
        intersects = not (
            m_max_col < min_col
            or m_min_col > max_col
            or m_max_row < min_row
            or m_min_row > max_row
        )
        if intersects:
            ranges.append(str(merged))
    return sorted(ranges)


def _cell_style_signature(cell) -> dict[str, Any]:
    font = cell.font
    fill = cell.fill
    border = cell.border
    alignment = cell.alignment
    return {
        'font': {
            'name': font.name,
            'size': font.sz,
            'bold': font.b,
            'italic': font.i,
            'underline': font.u,
            'color': 'normalized_black',
        },
        'fill': {
            'patternType': fill.patternType,
            'fgColor': _color_signature(fill.fgColor),
            'bgColor': _color_signature(fill.bgColor),
        },
        'border': {
            'left': _side_signature(border.left),
            'right': _side_signature(border.right),
            'top': _side_signature(border.top),
            'bottom': _side_signature(border.bottom),
        },
        'alignment': {
            'horizontal': alignment.horizontal,
            'vertical': alignment.vertical,
            'wrapText': alignment.wrapText,
            'textRotation': alignment.textRotation,
            'shrinkToFit': alignment.shrinkToFit,
        },
        'number_format': cell.number_format,
    }


def _side_signature(side) -> dict[str, Any]:
    return {
        'style': side.style,
        'color': _color_signature(side.color),
    }


def _color_signature(color) -> tuple[Any, ...] | None:
    if color is None:
        return None
    return (
        color.type,
        color.rgb,
        color.indexed,
        color.theme,
        color.tint,
        color.auto,
    )


def _is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith('=')


def _fidelity_issue(
    code: str,
    sheet: str,
    cell: str,
    message: str,
    expected: Any = None,
    actual: Any = None,
) -> dict[str, Any]:
    issue = {
        'severity': 'error',
        'code': code,
        'sheet': sheet,
        'cell': cell,
        'message': message,
    }
    if expected is not None:
        issue['expected'] = expected
    if actual is not None:
        issue['actual'] = actual
    return issue
