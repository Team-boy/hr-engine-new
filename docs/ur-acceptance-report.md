# UR T12 端到端验收报告

- 生成时间：2026-05-27 09:34:52
- 运行目录：`/home/hr-engine/data/acceptance/20260527093452`
- 主数据源：`/home/hr-engine/docs/副本我司发薪地统计5.27.xlsx`、`/home/hr-engine/docs/对外发薪地统计5.25.xlsx`
- 客户合作模式：`/home/hr-engine/data/templates/客户合作模式-吴(1).xlsx`
- 输出模板：`/home/hr-engine/docs/公司账单使用模板-初版5.26.xlsx`
- 主数据版本：1，错误 0，警告 17
- 客户合作模式版本：1，错误 0，警告 0
- 模板版本：1 `ur-template-20260527093453`
- 验收结果：9/9 通过，0 失败

## 样例结果

| 状态 | 样例 | 模式 | 批次 | 可输出 | 单据数 | 输出文件 |
| --- | --- | --- | --- | --- | ---: | --- |
| PASS | 普通客户 UR门店 + 池州，命中普通账户 | passthrough | 1 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_UR门店_2026_05_536646f3.xlsx |
| PASS | 对外付款 小友落地发薪，缺个税由系统补算 | passthrough | 2 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_UR门店_2026_05_2c9704a7.xlsx |
| PASS | 柴门 + 池州，命中柴门共管户 | passthrough | 3 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_柴门_2026_05_3849a148.xlsx |
| PASS | 柴门 + 池州-柴门专用，按 5.27 唯一简称直连专用账户 | passthrough | 4 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_柴门_2026_05_4e8c7e98.xlsx |
| PASS | 极物 + 安徽睿远，命中极物共管户 | passthrough | 5 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_极物_2026_05_87dc4908.xlsx |
| PASS | 柴门工资行缺发薪地，由客户合作模式补齐 | passthrough | 6 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_柴门_2026_05_8260a673.xlsx |
| PASS | 系统计算模式，工资表只给月计税工资 | system_calculate | 7 | 是 | 6 | /home/hr-engine/data/acceptance/20260527093452/outputs/ur_UR门店_2026_05_11185b71.xlsx |
| PASS | 未知客户 + 池州全称，多候选账户阻断正式输出 | passthrough | 8 | 否 | 4 | 批次存在发薪地/账户匹配错误，不能生成正式输出：第1行 [未知客户员工] 发薪地 '池州创铭景宏服务外包有限公司落地发薪' 存在多个候选账户，无法唯一确定 |
| PASS | 普通客户误填池州-柴门专用，阻断正式输出 | passthrough | 9 | 否 | 4 | 批次存在发薪地/账户匹配错误，不能生成正式输出：第1行 [UR门店员工] 发薪地 '池州-柴门专用' 指向专用账户，但当前客户不匹配 |

## 核心检查

| 样例 | 发薪地来源 | 匹配状态 | 候选账户 | 最终账号 | 账户性质 | 适用性 | 问题码 |
| --- | --- | --- | ---: | --- | --- | --- | --- |
| ordinary_ur_store | salary_row | matched | 1 | 12194678311010 | 一般户 | 全客户适用 |  |
| external_xiaoyou_derived_tax | salary_row | matched | 1 | 321010100100366887 |  | 小友专用 | tax_derived |
| chaimen_dedicated | salary_row | matched | 5 | 121946783110002 | 一般存款账户（柴门共管户） | 柴门专用 |  |
| chaimen_direct_short | salary_row | matched | 1 | 121946783110002 | 一般存款账户（柴门共管户） | 柴门专用 |  |
| jiwu_dedicated | salary_row | matched | 2 | 121939092410001 | 一般户(极物共管户） | 极物专用 |  |
| chaimen_default_location | client_cooperation | matched | 5 | 121946783110002 | 一般存款账户（柴门共管户） | 柴门专用 | pay_location_defaulted_from_cooperation |
| system_calculate | salary_row | matched | 1 | 12194678311010 | 一般户 | 全客户适用 |  |
| unknown_duplicate_blocked | salary_row | ambiguous_pay_location | 5 |  |  |  | adapter_warning, ambiguous_pay_location, cooperation_mode_unmatched |
| ordinary_special_short_blocked | salary_row | dedicated_account_client_mismatch | 1 | 121946783110002 | 一般存款账户（柴门共管户） | 柴门专用 | dedicated_account_client_mismatch |

## 交付检查清单

- PASS 主数据真实文件可导入，且无错误级问题
- PASS 客户合作模式真实文件可导入，且无错误级问题
- PASS 可输出样例均完成上传、计算、DocumentPlan 和正式 Excel 输出
- PASS 阻断样例禁止正式输出
- PASS 输出文件包含工资总表
- PASS 输出文件包含合计发薪明细
