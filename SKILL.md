---
name: word-to-pdf-faithful
description: 在本机将 Word(.doc/.docx) 保真转换为 PDF。当需要将论文、作业、报告等 Word 文档导出为排版与字体完全一致的 PDF（如课程作业归档、批量提交打包、对外发送定稿）时使用本技能。通过 MS Word / WPS 的 COM 自动化（SaveAs2 FileFormat=17 = wdFormatPDF）导出，确保中文、特殊标题字体、封面排版不走样。已知 LibreOffice 对带特殊/装饰性标题字体的论文会出现字形错乱（渲染成无关汉字），因此不作为主力引擎。
agent_created: true
---

# Word → PDF 保真转换（Word/WPS COM）

## Overview

把 Word 文档（`.doc` / `.docx`）转换为**排版与字体完全保真**的 PDF。
核心结论：本机用 **MS Word 或 WPS 的 COM 自动化另存为 PDF** 才可靠；
LibreOffice 的 `soffice --convert-to pdf` 对带特殊标题字体的论文会字形错乱，
绝不能用于论文/作业类文档。

## When to use

- 把 Word 作业/论文/报告转成 PDF 归档或发送，且要求「格式不变、保真」。
- 用户反馈「转出来的 PDF 字体/封面不对、乱码、排版走样」。
- 批量把一批 Word 导出为 PDF。

## Quick start

```bash
SKILL=scripts/convert.py

# 单/多文件，指定输出目录（推荐带 --json 便于程序判断）
python "$SKILL" --input 论文.docx --input 报告.doc --outdir ./pdf --json

# 整目录批量
python "$SKILL" --input-dir ./作业 --outdir ./作业pdf --json

# 强制用 WPS 引擎 / 允许覆盖已有 PDF
python "$SKILL" --input 论文.docx --engine wps --overwrite --json
```

## 参数与返回

| 参数 | 说明 |
|------|------|
| `--input FILE` | 输入 `.doc/.docx`，可多次指定 |
| `--input-dir DIR` | 转换目录内所有 `.doc/.docx`（不递归） |
| `--outdir DIR` | 输出目录，默认与输入同目录 |
| `--engine auto\|word\|wps` | 默认 `auto`＝Word 优先、失败退 WPS |
| `--overwrite` | 允许覆盖同名 PDF；**默认跳过**，零损失 |
| `--kill-stale` | 转前强杀残留 Office/WPS 进程。**警告：会丢失用户未保存内容**，仅在确认无人正在编辑时启用 |
| `--json` | 输出 `{ok, ok_count, skipped, failed, total, engine, results[]}` |

每条 `results[]` 含 `status`(`ok`/`skipped`/`failed`)、`engine`、`method`、`size`、
`pages`、`cjk_p1`（首页中文字数，快速判断是否乱码）。
退出码：`0` 无失败（含全跳过）、`1` 有失败、`2` 环境或参数错误。

## 已验证的引擎矩阵（2026-11-07 实测，源文件：示例课程论文）

| engine | 实际引擎 | 方法 | 大小 | 页数 | 首页中文字 |
|--------|---------|------|------|------|-----------|
| `auto` | Word | `SaveAs2` | 508124 B | 11 | 72 |
| `wps` | WPS | `SaveAs2` | 377827 B | 11 | 72 |
| — | LibreOffice | `--convert-to pdf` | — | — | **禁止用于论文** |

`wps` 产出的 377827 B 与课程目录中已确认无误的那份完全一致，可复现。
每个引擎内还有降级链：`SaveAs2(17)` → `ExportAsFixedFormat(17)`，任一产出合法 PDF 即成功。

## 本机环境事实（已实测，避免重复踩坑）

- **当前不是管理员账户**，但无需管理员：COM 自动化走用户态，不碰系统目录。
- **WPS 已装**（`F:\软件\12.1.0.29161\office6\wps.exe`、`C:\files\office6\wps.exe`），
  **MS Word 已装**（`C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE`）。
- 沙箱里的 `which` / `find` 扫不到上述路径属正常（探测方式不准），
  **不要据此判定「没装」**；直接 `win32com.client.DispatchEx(...)` 即可。
- COM 依赖 **pywin32**；WorkBuddy 自带的是原生 Windows Python（platform=win32），
  脚本已内置「缺失则自动从官方 PyPI 安装」。
- 页数/中文校验依赖 **pypdf**（可选）；未安装时跳过该校验，不影响转换。

## Critical gotchas（务必遵守）

1. **不要用 LibreOffice 转论文。** 它对正文没问题，但遇到封面/标题的**特殊标题字体**
   会错误替换成微软雅黑子集且字形错位（肉眼表现为「味住匕义」这类错字、字段竖排断字）。
   普通无特殊字体的文档可用，论文/作业一律走 Word/WPS COM。
2. **WPS 的 `SaveAs(32)` 不是 PDF**：实测写出的是 OLE/DOC（`D0 CF 11 E0` 头）。
   必须用 `SaveAs2(..., FileFormat=17)` 或 `ExportAsFixedFormat(..., 17)`。
3. **必须校验输出头 `%PDF-`**：否则会静默产出打不开的「假 PDF」。脚本已内置。
4. **绝不默认强杀 `winword.exe` / `wps.exe`**：用户可能正在编辑未保存的文档。
   脚本用 `DispatchEx` 创建独立实例、只 `Quit` 自己创建的对象；
   `--kill-stale` 是显式可选项，需人工确认后才用。
5. **默认不覆盖已有 PDF**：重跑会 `skipped`，需 `--overwrite` 才覆盖。
   这保证课程目录里已确认的成品不会被误替换。
6. **源文件先拷到 ASCII 临时目录**再转，规避中文路径/特殊文件名对嵌入字体的干扰；
   最终 PDF 落回用户指定的真实输出目录。
7. 打开文档时用 `ReadOnly=True`，避免改写源文件。

## Verification

- 转换后确认输出头为 `%PDF-`，且 `pages / cjk_p1` 正常（首页能抽到大量中文即说明未乱码）。
- 对封面有疑虑时，若本机装有 LibreOffice，可用 `soffice --convert-to png` 把首页
  渲染成图**仅用于肉眼复核**（渲染检查是可以的，禁止的是用它做转换）。
  如需 LibreOffice 渲染复核，请自行安装，此步骤当前不可用；
  直接用任意 PDF 阅读器打开首页查看即可替代。
- 归档场景：核对 PDF 页数、姓名学号、中文字数是否达标，再放回课程目录。

## Resources

- `scripts/convert.py` — 保真转换主脚本（Word/WPS COM、双方法降级、`%PDF-` 校验、
  独立实例、零损失覆盖策略、可选 pypdf 校验）。
