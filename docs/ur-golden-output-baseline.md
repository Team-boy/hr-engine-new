# UR Golden Output 回归基线

本文档用于 T19 阶段结构化整改。目标是在拆分和整理代码前，先固化当前 UR 输出行为，后续每次重构都用结构化对比证明“现有逻辑没有改变”。

## 范围边界

T19.1 只建立对比工具和回归样本基线，不调整业务逻辑：

- 不修改客户模板 Excel。
- 不修改输入范本字段。
- 不修改数据库历史数据。
- 不切换主数据版本。
- 不改变前端交互流程。
- 不改变任何现有输出逻辑。

当前必须保持的关键业务行为：

- 发放申请只包含实发工资，不包含个税。
- 付款通知 `H23` 从 `合计发薪明细` 汇总 `实发 + 个税`。
- 付款通知 `H25/H26` 服务费和税费逻辑不变。
- 付款单/开票单工资小计仍为 `实发 + 个税`。
- 转顾问/转易优聘服务费只在总组合计层体现。
- 输出 Excel 所有有内容单元格字体颜色统一黑色。
- sheet 顺序保持现有 DocumentPlan 排序规则。

## 对比工具

工具路径：

```bash
tools/compare_ur_workbook.py
```

基础用法：

```bash
backend/.venv/bin/python tools/compare_ur_workbook.py expected.xlsx actual.xlsx
```

指定关键单元格：

```bash
backend/.venv/bin/python tools/compare_ur_workbook.py expected.xlsx actual.xlsx \
  --cell '付款通知!H23' \
  --cell '付款通知!H25' \
  --cell '安徽睿远-发放申请!G16'
```

指定模板区域：

```bash
backend/.venv/bin/python tools/compare_ur_workbook.py expected.xlsx actual.xlsx \
  --region '付款通知!B15:I30' \
  --region '转顾问-合计付款!B15:I25'
```

对比内容：

- sheet 顺序和 sheet 名称。
- 单元格值和公式。
- 合并单元格。
- 行高和列宽。
- 字体、边框、填充、对齐、数字格式。
- 字体颜色按当前输出规范统一视为黑色，不作为失败差异。

工具约定：

- 无差异时退出码为 `0`，输出 `No workbook differences.`。
- 有差异时退出码为 `1`，逐条输出差异代码、位置、期望值和实际值。
- 不做二进制文件对比，避免 Excel 内部时间戳、calc chain、内部 id 造成误报。

## 建议纳入基线的样本

### 1. 尚客优-武侯祠店

覆盖目的：

- 自发 + 转顾问组合。
- 付款通知工资费用从 `合计发薪明细` 汇总。
- 发放申请只取实发工资。
- 转顾问服务费只在合计付款层体现。

建议锁定断言：

- `付款通知!H23`
- `付款通知!H25`
- `付款通知!H26`
- `安徽睿远-发放申请!G16`
- `安徽睿远-发放申请!H16`
- `成都-发放申请!G16`
- `成都-发放申请!H16`
- `转顾问-合计付款!H19`
- `转顾问-合计付款!H21`
- `转顾问-合计付款!H25`
- 所有有内容单元格字体颜色为黑色。
- 输出验收 `issue_count = 0`。

### 2. 柴门

覆盖目的：

- 客户专用/共管户匹配。
- `池州` 映射到 `池州-柴门专用`。
- 柴门当前服务费按主数据空值和系统规则处理为 0。

建议锁定断言：

- `付款通知!A1`
- `付款通知!A2`
- `池州-柴门专用-发放申请!A1`
- `池州-柴门专用-发放申请!G16`
- `池州-柴门专用-发放申请!H16`
- `池州-柴门专用-发薪明细` 表头顺序。
- 输出验收 `issue_count = 0`。

### 3. 服务费客户

覆盖目的：

- 工资总表存在 `服务费` 或 `服务费含税` 字段时，付款通知服务费展示。
- `服务费` 和 `服务费含税` 均按服务费处理。
- 工资表无服务费字段时，付款通知服务费行保持空。

建议锁定断言：

- `付款通知!H23`
- `付款通知!F25`
- `付款通知!G25`
- `付款通知!H25`
- `付款通知!G26`
- `付款通知!H26`
- 输出验收 `issue_count = 0`。

### 4. T13 转顾问/转易优聘样本

覆盖目的：

- 转顾问、转易优聘总组合计付款和合计开票。
- 分公司付款、发放申请、发薪明细排序。
- 分公司付款/开票 H1/H2 和汇款信息绑定规则。
- 分公司发放申请只取实发工资。

建议锁定断言：

- sheet 顺序完整列表。
- `转顾问-合计付款!A1/A2`
- `转顾问-合计付款!H19/H21/H25`
- `转顾问-合计开票!I19/H19/H21/H23`
- `苏州-付款!A1/A2/K8/K9/K10/H19/H21/H23`
- `苏州-发放申请!A1/J8/J9/J10/G16/H16`
- `转易优聘-合计付款!A1/A2/H19/H21/H25`
- `青岛-付款!A1/A2/K8/K9/K10/H19/H21`
- `青岛-发放申请!A1/J8/J9/J10/G16/H16`
- 输出验收 `issue_count = 0`。

### 5. 对外付款样本

覆盖目的：

- 对外付款单按模板拆为实发、个税、服务费。
- 汇款信息来自对外发薪地主数据。
- 付款通知公司控制只影响付款通知和指定表单 A1，不破坏 A2/汇款信息绑定。

建议锁定断言：

- `对外付款-*-付款单` 或 `对外付款-*` 的 `A1/A2`
- `K8/K9/K10`
- `C16/C17/C18`
- `E16/E17`
- `H16/H17/H18`
- `H21`
- 输出验收 `issue_count = 0`。

### 6. 字段规范映射样本

覆盖目的：

- `规范字段6.16.xlsx` 当前 active 字段规范。
- 客户信息、客户简称、前端选择三类字段规范来源。
- 实际输入工资总表字段不规范时，通过字段规范映射到标准字段。
- 输出明细表头仍按实际输入工资总表字段顺序。

建议锁定断言：

- `工资总表` 表头顺序。
- `合计发薪明细` 表头顺序。
- 拆分发薪明细表头顺序。
- 字段映射问题列表中的 error/warning 数量。
- 可疑映射 warning 不阻断正式输出，必填字段缺失 error 阻断正式输出。

## 每次结构化整改后的最低验证命令

新增工具测试：

```bash
backend/.venv/bin/python -m pytest backend/tests/test_compare_ur_workbook.py -q
```

UR 核心回归：

```bash
backend/.venv/bin/python -m pytest \
  backend/tests/test_ur_template_renderer_t6.py \
  backend/tests/test_ur_document_plan_t5.py \
  backend/tests/test_ur_output_regression_t13.py \
  backend/tests/test_ur_template_fidelity_t14.py \
  backend/tests/test_ur_output_validation_t15.py \
  -q
```

batch 88 真实样本输出：

```bash
backend/.venv/bin/python - <<'PY'
import sys
sys.path.insert(0, 'backend')
from core.ur_template_renderer import URTemplateRenderer
output = URTemplateRenderer().render_batch(88)
print(output['filename'])
print(output['output_path'])
print(output.get('validation', {}).get('summary'))
PY
```

batch 88 必查结果：

- `validation.summary.issue_count = 0`
- `付款通知!H23` 来自 `合计发薪明细` 的实发列 + 个税列。
- `付款通知!H25/H26` 服务费和税费逻辑保持现状。
- 所有 `*-发放申请!G16` 只取实发工资。
- 所有 `*-发放申请!H16` 为空。
- `non_black_count = 0`。

## 后续 T19 拆分门禁

后续每次拆分 `ur_template_renderer.py`、`ur_document_planner.py` 或其他核心模块前，必须先生成当前基线输出；拆分后再生成同一批次输出，并使用 `tools/compare_ur_workbook.py` 比较关键区域。

若比较出现差异：

1. 先判断差异是否来自本次明确要求的业务变更。
2. 如果不是明确业务变更，必须回退或修正实现。
3. 不允许以“重构后更合理”为理由接受输出差异。
