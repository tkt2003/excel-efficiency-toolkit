# 发布检查清单

## 打包前检查

- 完成 `SECURITY_RELEASE_CHECKLIST.md` 中的发布前安全与可靠性检查。

```powershell
git status --short
python -m py_compile src\excel_efficiency_toolkit\app.py
python -m pytest tests/test_clear_by_color_ops.py --basetemp .pytest_clear_by_color_tmp
git diff --check
Remove-Item -Recurse -Force .pytest_clear_by_color_tmp -ErrorAction SilentlyContinue
```

只改发布说明、帮助入口、版本号时，不需要跑全量测试；如改动 Excel 业务逻辑，应补充相关测试。

## 打包命令

```powershell
powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
```

## 打包后检查

```powershell
Get-Item .\dist\老头表格助手.exe
```

- `dist\老头表格助手.exe` 是否存在。
- `dist` 构建产物名是否为 `老头表格助手.exe`，不能出现中文乱码。
- 最终发布包中的 exe 是否重命名为 `老头表格助手_v1.3.0.exe`。
- exe 能否正常启动。
- 主窗口标题是否显示 `老头表格助手 v1.3.0`。
- 主界面按钮是否正常显示。
- 【使用说明】入口是否能打开。
- exe 同目录没有 `使用说明.txt` 时，【使用说明】是否显示内置简版说明且不报错。
- 【关于】弹窗是否能打开。
- 【按颜色清空内容】按钮是否仍在。
- 【数据穿透查询】弹窗是否能打开。
- 【按模板批量生成 Excel】弹窗是否能打开。
- 日志区是否正常显示。

## 发布包建议

- 建议将 `老头表格助手_v1.3.0.exe` 和 `使用说明.txt` 放在同一个文件夹发布，本地压缩包命名为 `老头表格助手_v1.3.0.zip`（GitHub Release 上传资产使用纯英文名 `excel-efficiency-toolkit-v1.3.0.zip`，与本地中文 ZIP 内容及 SHA256 一致）。
- 如果只发 exe，也要保证软件内【使用说明】能显示内置简版说明。
- 发布前用副本文件完成最小人工冒烟。

## 不提交内容

- `dist/`
- `build/`
- `*.spec`
- `.pytest_clear_by_color_tmp`
- 临时规则表
- 临时 Excel 文件
- 测试输出文件

## 最小人工冒烟清单

1. 启动 exe。
2. 确认标题为 `老头表格助手 v1.3.0`。
3. 确认主按钮显示正常。
4. 确认【拆分导出】页面正常，并包含：
   - 按工作表拆分文件
   - 按列拆分
   - 按行拆分
5. 点击【按列拆分】，确认可以看到“列字母 + 表头名称”，且可选择：
   - 拆分为工作表
   - 拆分为多个文件
   然后取消。
6. 点击【按行拆分】，确认可选择：
   - 每行一份
   - 每 N 行一份
   - 文件模式下可以选择命名列
   - 工作表模式下不强制要求命名列
   然后取消。
7. 确认执行前预览弹窗正常（显示源 Sheet、数据行数、拆分方式、预计生成数量、命名依据）。
8. 确认执行中取消按钮存在且界面不锁死。
9. 点击【使用说明】，确认能打开 `使用说明.txt` 或显示内置简版说明。
10. 点击【关于】，确认版本号和阶段说明正确。
11. 确认【按颜色清空内容】按钮仍在。
12. 点击【数据穿透查询】，确认模式选择弹窗能打开，然后取消。
13. 点击【按模板批量生成 Excel】，确认模式选择弹窗能打开，然后取消。
14. 确认日志区正常显示操作记录。

## 官网同步发布及线上下载验证

- 将正式 ZIP 上传至老头附注助手官网对应的 Cloudflare R2 存储桶 `audit-notes-sync-releases`（按版本号分目录存放：`tools/excel-efficiency-toolkit/vX.Y.Z/excel-efficiency-toolkit-vX.Y.Z.zip`，保留历史发布包不覆盖）。
- 更新官网项目 `D:\Project\audit-notes-sync-website` 中的以下文件：
  - `_redirects`：更新 `/download/table-helper` 302 跳转至新版 R2 直链；
  - `download.html` 与 `tools.html`：同步更新老头表格助手的版本号、实际工具数量、功能简介、下载链接、发布日期、文件大小、SHA256 校验信息及更新日志；
  - 不改动老头附注助手自身的版本号、下载链接、授权、支付及官网整体布局。
- 运行官网测试脚本（`pwsh` 执行 `tests/*.ps1`）并确认全部通过。
- 执行 `D:\Project\audit-notes-sync-website\publish.ps1` 部署官网到 Cloudflare Pages，并同步提交推送官网源码仓库。
- 实际访问线上官网（`https://fuzhu.aceari.com/download`、`https://fuzhu.aceari.com/tools`）及短链 `https://fuzhu.aceari.com/download/table-helper`，确认显示版本号与工具数量准确，并通过线上入口实际下载发布包，核对字节大小与 SHA256 一致。
- 确认历史版本发布包仍可正常访问，未被覆盖或删除。
