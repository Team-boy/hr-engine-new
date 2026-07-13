# UR 字段规范版本记录

## 当前生效文件

- 文件：`docs/规范字段6.16.xlsx`
- 建议版本名：`field-mapping-20260616`
- Profile 数量：17
- 用途：UR 工资拆表字段规范映射、前端字段规范下拉、历史批次重新解析。

## 6.16 主要变化

相对 `docs/规范字段.xlsx` / `docs/规范字段(6.10).xlsx`：

- Profile 从 3 个扩展到 17 个。
- 旧 `融通` 拆分为：
  - `融通司机`
  - `融通劳务`
- 新增典型 Profile：
  - `UR兼职`
  - `尚美总部保洁`
  - `尚寓保洁`
  - `香蕉FUN酒店`
  - `光谷店`
  - `唐岛湾店`
  - `尚客优-武侯祠店`
  - `五四店`
  - `鲸喜连连（上海虹桥韩国街店）`
  - `青岛雅高店`
  - `鲸喜连连（广州体育中心店）`
  - `尚润`
  - `柴门`

## 导入方式

后端默认字段规范文件已指向 `docs/规范字段6.16.xlsx`。

可通过现有服务导入并激活：

```python
from core.ur_db import URDB
from core.ur_field_mapping import URFieldMappingVersionService

service = URFieldMappingVersionService(URDB("backend/db/hr_engine.db"))
service.import_from_file(
    "/home/hr-engine/docs/规范字段6.16.xlsx",
    version_name="field-mapping-20260616",
    activate=True,
)
```

## 验收要求

- `active_version.source_file` 指向 `docs/规范字段6.16.xlsx`。
- `/api/ur/field-profiles` 返回 6.16 新 Profile。
- 使用 `融通司机`、`融通劳务`、`UR兼职`、`柴门` 等 Profile 上传或重新解析时，`field_mapping_details` 能命中对应映射。
- 历史批次不覆盖；重新解析生成新批次并记录 `source_batch_id`。
