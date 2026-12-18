# qingflows-tools

轻流（Qingflow）Excel 批量录入与表单诊断技能工具集，覆盖：
- 表单元数据检查（公式字段 `queDefaultType=3`、选项列表与“只读必填”预检冲突检测）
- Excel 双模式内嵌图片提取（浮动图片 `_images` 与 WPS/Excel `=DISPIMG(...)` 单元格图片）
- 批量公式预计算与异常预警示例

## 目录结构

```text
qingflows-tools/
├── SKILL.md
├── README.md
└── scripts/
    ├── inspect_form_meta.py
    ├── extract_excel_images.py
    └── calc_contract_formulas.py
```

## 快速使用

1. **检查表单元数据与公式**：
   ```powershell
   <qingflow-app-user-mcp>\.npm-python\Scripts\python.exe scripts/inspect_form_meta.py --app-key <APP_KEY>
   ```
2. **提取 Excel 内嵌图片（需带 Pillow 的系统 Python）**：
   ```powershell
   python scripts/extract_excel_images.py --excel <PATH_TO_XLSX> --out-dir <OUT_DIR>
   ```
3. **预览公式计算与负数预警**：
   ```powershell
   python scripts/calc_contract_formulas.py --excel <PATH_TO_XLSX> --start-row 2
   ```
