# 老头表格助手

## 软件定位

老头表格助手是一个面向审计、财务、报表整理场景的 Excel 效率工具，主要运行环境为 Windows + Microsoft Excel，附带少量批量维护功能。

本仓库用于维护工具源码、打包脚本和发布前检查资料。

## 主要功能

- 一簿按工作表拆分为多个文件
- 多表合并到一个新表
- 多簿到一簿
- 按列拆分（支持拆分为工作表或多个 Excel 文件）
- 按行拆分（支持每行一份、每 N 行一份，可输出工作表或多个 Excel 文件）
- 生成带链接的工作表目录
- 批量删除工作表
- 批量更换多文件链接
- 按颜色汇总求和
- 按颜色清空内容
- 批量重命名文件
- 批量重命名工作表
- Word 批量替换（统一替换 / 分别替换）
- 数据穿透查询
- 按模板批量生成 Excel
- 选区 ROUND 保留两位

## 使用方式

普通用户优先使用发布包中的 `老头表格助手.exe`。

新版主界面采用左侧分组导航和功能卡片布局，功能名称与原有按钮保持一致。

源码运行：

```powershell
python run_app.py
```

或：

```powershell
python -m src.excel_efficiency_toolkit.app
```

## 安全说明

- 批量删除、批量重命名、按颜色清空、按模板批量生成等功能会修改或生成较多文件，建议先备份或先用副本试跑。
- `.xls` 老格式在部分功能中不支持，建议先用 Excel 另存为 `.xlsx` 或 `.xlsm`。
- 带外部链接的 Excel 文件处理前建议先用副本试跑，并在处理后检查链接是否正常。
- 多数写入当前工作簿的功能不会自动保存，检查无误后再由用户自行保存。

## 文档

详细使用说明请查看：`使用说明.txt`

发布前检查请查看：`RELEASE_CHECKLIST.md`

发布前安全与可靠性检查请查看：`SECURITY_RELEASE_CHECKLIST.md`

## 开发与打包

安装依赖：

```powershell
pip install -r requirements.txt
```

发布前基础检查：

```powershell
python -m py_compile src\excel_efficiency_toolkit\app.py
python -m pytest tests/test_clear_by_color_ops.py --basetemp .pytest_clear_by_color_tmp
git diff --check
```

打包 Windows exe：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
```

打包产物：

```text
dist\老头表格助手.exe
```

## 当前状态

当前版本：v1.2.2。

v1.2.2 重点优化拆分工作流：
- 拆分列可显示表头名称，减少记忆 A/B/Q 等列号
- 按行拆分为文件时可按指定列命名，例如按姓名生成文件
- 增加拆分前预览及执行中取消
- 优化 Excel COM 生命周期，避免误关闭用户 Excel 或遗留后台 Excel 进程
- 改进合并单元格/多级表头识别

历史版本说明：
- v1.2.0 完善 Excel 拆分能力：按列拆分支持输出为工作表或多个 Excel 文件，并新增按行拆分，可按每行或每 N 行生成工作表/独立文件；拆分过程通过 Excel 原生工作表复制尽量保留格式、列宽行高、打印设置、页眉页脚和图形对象。
