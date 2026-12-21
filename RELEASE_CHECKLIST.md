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
