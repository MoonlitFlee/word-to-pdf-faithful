# word-to-pdf-faithful

一个面向 Windows 的 Word → PDF 保真转换技能/脚本：优先调用本机 **Microsoft Word**（COM `SaveAs2`），其次 **WPS**（COM `SaveAs`），避免 LibreOffice 常见的字体替换、封面走样与乱码问题。

## 内容

```
SKILL.md           技能说明（适用场景、调用方式、引擎矩阵、排障）
scripts/convert.py 转换脚本（Python，COM 自动化，支持单文件/批量/JSON 输出）
```

## 用法

```bash
# 单文件 / 多文件
python scripts/convert.py --input 论文.docx --input 报告.doc --outdir ./pdf --json

# 整目录批量
python scripts/convert.py --input-dir ./作业 --outdir ./作业pdf --json
```

- `--json` 输出 `results[]`：`status`（ok / skipped / failed）、`engine`（Word / WPS / LibreOffice）、`method`、`size`、`pages`、`cjk_p1`（首页中文字数，快速判断是否乱码）。
- 退出码：`0` 无失败（含全跳过）、`1` 有失败、`2` 环境或参数错误。
- 脚本会在临时目录以只读方式打开副本再转换，不改动原文件；同目录已有同名 PDF 时默认跳过（可用参数覆盖，详见 `--help`）。

## 环境要求

- Windows 10 / 11，64 位；
- 已安装 Microsoft Word 或 WPS Office（任一即可）；
- Python 3.9+（仅用标准库与 `pywin32`，详见脚本顶部说明）。

## 引擎选择

`auto` 模式下按 Word → WPS 顺序尝试；已知矩阵与实测结果见 `SKILL.md`。如需强制引擎可传 `--engine word|wps`（以脚本 `--help` 为准）。

## 说明

- 原技能用于课程作业/论文的 PDF 归档；本仓库已移除个人路径与示例中的真实姓名信息。
- `SKILL.md` 按通用 Agent Skill 格式编写，可放入支持 `SKILL.md` 的助手目录使用，也可直接当 CLI 工具使用。

## 许可

MIT License，见 `LICENSE`。
