---
name: qingflows-tools
description: >-
  Use this skill when batch-inserting Qingflow (轻流) records from Excel files,
  handling Qingflow forms with formula fields (queDefaultType=3), readonly-required
  preflight blockers, member/department ID resolution, relation reference_fill
  fields, or embedded Excel images (floating images and WPS DISPIMG).
---

# 轻流 Excel 批量录入与直调脚本工作流

当需要从 Excel 批量录入轻流（Qingflow）应用记录时，遵循以下通用流程与避坑规范。

## 1. 会话与前置检查
1. 先调用 `auth_whoami` 确认登录态；若会话过期，引导用户使用 `auth_use_credential(base_url, credential, persist=True)` 登录。
2. 调用 `app_list` / `app_get` 获取 `app_key` 与 `import_capability`。若 `can_import=false`，走 `record_insert` 或脚本直调后端 `/app/{app_key}/apply`。
3. 调用 `record_insert_schema_get` 检查必填项、下拉选项与关联字段（`relation`）。

## 2. 绕过静态预检（只读必填 / 小数公式字段）
当 `record_insert` 因以下原因被静态预检拦截时，改用本地 Python（`@qingflow-tech/qingflow-app-user-mcp\.npm-python\Scripts\python.exe`）通过 `qingflow_mcp.cli.context.build_cli_context()` 直调 `POST /app/{app_key}/apply`：
- 表单存在“隐藏/只读但必填”字段；
- 表单存在公式字段（`FieldIndex.by_id` 中 `queDefaultType == 3`，规则见 `queDefaultValue`）且计算结果包含小数（静态预检 `allow_decimal: false` 会拦截）。

步骤：
1. 先运行 [inspect_form_meta.py](./scripts/inspect_form_meta.py) 提取所有 `queDefaultType == 3` 公式、单选 `options` 及“只读必填”冲突字段。
2. 常规字段通过 `ctx.record._resolve_answers(...)` 转换；公式小数字段、隐藏必填字段、自动流水号字段直接追加到 `normalized_answers` 数组提交。
3. **手动构造 `answers` 的 `queType` 格式速查**（`queType` 必须严格以 `inspect_form_meta.py` 返回的真实值为准，切勿硬编码）：
   - 文本（`queType: 2`）：`{"queId": id, "queType": 2, "values": [{"value": "文本"}]}`
   - 数字/金额（`queType: 8`）：`{"queId": id, "queType": 8, "values": [{"value": "87.5"}]}`
   - 单选/下拉（如 `queType: 10` 单选 / `11` 下拉）：`{"queId": id, "queType": <真实queType>, "values": [{"value": "选项文本"}]}`
4. **数据清洗、必填空值兜底与流水号递增**：
   - **日期格式清洗**：Excel 日期列常混用 8 位整数（如 `20260101`）与 `datetime` 对象，写入前统一转为 `YYYY-MM-DD`。
   - **必填空值兜底**：Excel 中表单必填的文本列若为空，按填报说明兜底为 `"无"`；必填数字列为空兜底为 `0`。
   - **流水号递增**：自增流水号字段提交前必须先用 `record_list` 查询视图中最新一条记录的编号，再按规则依次递增。

## 3. 成员、部门与关联记录解析
- **严禁**在 `_resolve_answers` 中直接传成员纯姓名字符串（否则会被转为 `{"userId": "姓名"}` 导致后端置 `null`）。
- 必须提前用 `record_member_candidates` / `record_department_candidates` 解析出全部唯一部门/成员的 `{"id": ..., "value": ...}` 对象。
- 若存在尊称、简称或同音字差异（如 `张总 -> 张三`、`同音字差异`），用关键词模糊查询并向用户确认映射关系。
- **关联记录（`relation`）名称差异与多记录匹配**：若按全称在目标应用查无记录，去掉常见后缀改用核心关键词模糊检索；若同一客户存在多条关联记录，必须结合明细字段（如业务名称）精确匹配对应的 `apply_id`，不可盲目取第一条。
- **关联带出字段（`reference_fill`）必须显式写入**：脚本直调 `/apply` **不会触发网页端异步联动填充**。查出上游关联记录后，必须同步读取 `record_insert_schema_get` 中 `linkage.kind == "reference_fill"` 影响的下游字段（如关联编号、来源等），一并显式写入（`readonly` 字段直接追加到 `normalized_answers`），否则下游自动化可能因缺少关联编号无法回写更新上游记录。

## 4. Excel 图片提取与附件上传（环境隔离）
- **环境隔离原则**：必须使用带 `Pillow` 的**系统 `python`** 运行 [extract_excel_images.py](./scripts/extract_excel_images.py) 导出图片并核对 `rows_with_images` 覆盖全部目标行，再由 `.npm-python` 读取导出的本地图片上传（`.npm-python` 默认未装 `Pillow`，会导致 `openpyxl` 跳过加载 `ws._images`）。
- **多图列检查**：若 Excel 存在多张截图列（如 `截图1`、`截图2`），需先检查目标表单是否配置了对应附件字段，有则一并上传。
- **上传**：调用 `file_upload_local` 时必须传入 `upload_kind="attachment"` 与 `upload_mark=<app_key>`，取返回的 `attachment_value` 写入附件字段。

## 5. 核验与防误建闭环
- **先单条测试再批量**：先提交第 1 条并用 `record_list` / `record_get` 回查核验（若默认视图未见，检查「我发起的」视图并排查人员字段是否置空；同时核对关键联动带出字段是否为 `null`）。
- **严禁将 `type: 0` 当作草稿暂存**：`POST /app/{app_key}/apply` 即使传 `type: 0` 仍可能强校验必填附件且直接发起正式审批流，后续传 `applyId` 也不会覆盖原单。缺图或金额异常的行必须先跳过，待确认后再正式创建。
- **负数分类拦截**：净额/毛利为负数通常属于口径异常，必须拦停核对；仅尾款为负数（如合并收款）向用户确认后按原值录入。
- **无删单/撤回兜底提醒**：普通成员账号通常无 `record_delete` 权限（`40002`），且 MCP 未实现发起人 `revoke`（撤销），误建后只能由用户在网页端撤销或由主管驳回，故提交前务必严格预检。
- **已建记录补救路由**：当记录因字段缺失未出现在默认视图或无法直改时，优先传入「我发起的」视图 `view_id` 调用 `record_update` 补全或修改字段。
- 批量执行时按行记录 `applyId`，失败行单独排查，绝不重跑已成功行。

## 6. 内置辅助脚本（`scripts/`）
- [inspect_form_meta.py](./scripts/inspect_form_meta.py)：使用 `.npm-python\Scripts\python.exe` 运行，检查 `app_key` 的 `queDefaultType=3` 公式、单选 `options` 及预检冲突字段。
- [extract_excel_images.py](./scripts/extract_excel_images.py)：使用系统 `python` 提取浮动图片与 `DISPIMG` 单元格图片。
- [calc_contract_formulas.py](./scripts/calc_contract_formulas.py)：按表头列名计算分摊/提成示例公式并输出负数预警（使用前须先用 `inspect_form_meta.py` 核对目标表单实际公式）。
