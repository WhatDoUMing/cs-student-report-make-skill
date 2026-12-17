# 计算机实验报告 Skills

[![测试](https://github.com/WhatDoUMing/cs-student-report-make-skill/actions/workflows/test.yml/badge.svg)](https://github.com/WhatDoUMing/cs-student-report-make-skill/actions/workflows/test.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

把实验指导书、源码和运行记录整理成可编辑的 Word 报告。数据库、Python、C 语言数据结构各有一套独立的 Skill，可以按课安装，也可以直接运行仓库里的排版脚本。

| 课程 | Skill 调用名 | 适用场景 | 示例 |
| --- | --- | --- | --- |
| 数据库 SQL | [`$sql-report-make`](skills/sql_report_make/SKILL.md) | 六列报告表、SQL 文件引用、真实执行截图、嵌套数据表 | [配置](skills/sql_report_make/examples/demo/config-example.json) / [正文](skills/sql_report_make/examples/demo/实验报告.md) |
| Python 程序设计 | [`$python-report-make`](skills/python-report-make/SKILL.md) | 逐题编写伪代码，配对源码、运行截图与结果分析，按需打包源码 | [配置](skills/python-report-make/examples/demo/config.json) / [示例程序](skills/python-report-make/examples/demo/readings.py) |
| C 语言数据结构 | [`$data-structure-report-make`](skills/data-structure-report-make/SKILL.md) | 保留独立封面，说明存储结构、算法和复杂度，核对关键代码与运行结果 | [配置](skills/data-structure-report-make/examples/demo/config.json) / [顺序栈示例](skills/data-structure-report-make/examples/demo/stack.c) |

**从旧版 SQL 升级**    仓库保留 `skills/sql_report_make/`、`make_sql_report.py` 和原配置字段。新版 Skill 调用名使用连字符。更新已有安装前先备份本地修改，避免同时加载旧版和新版。若配置显式指定了母本或脚本，请确认文件与映射有效。缺失的引用会报错。

## 安装

运行 Word 生成器需要 Python 3.10 或更高版本和 `python-docx`。

```bash
python -m pip install "python-docx>=1.1"
```

### 下载 ZIP 安装（推荐）

在 [GitHub Releases](https://github.com/WhatDoUMing/cs-student-report-make-skill/releases/latest) 下载三合一包或单科包。解压后，把需要的文件夹直接复制到 Codex 的 `skills` 目录。默认位置为 `~/.codex/skills/`。如果设置了 `CODEX_HOME`，请使用该目录下的 `skills/`。

例如，安装 Python 后应能看到 `skills/python-report-make/SKILL.md`。重新打开助手即可使用。

### 从源码安装

```bash
git clone https://github.com/WhatDoUMing/cs-student-report-make-skill.git
cd cs-student-report-make-skill
```

将需要的技能文件夹完整复制到助手的技能目录。每个目录包含 `SKILL.md`、界面信息、脚本和示例。下面的命令从仓库根目录执行，适用于首次安装。只需一门课时保留对应的复制命令即可。

**Windows PowerShell**

```powershell
$homeDir = if ($env:CODEX_HOME) { $env:CODEX_HOME } else { Join-Path $HOME '.codex' }
$dest = Join-Path $homeDir 'skills'
New-Item -ItemType Directory -Force -Path $dest | Out-Null
Copy-Item -Recurse -LiteralPath 'skills/sql_report_make' -Destination (Join-Path $dest 'sql-report-make')
Copy-Item -Recurse -LiteralPath 'skills/python-report-make' -Destination $dest
Copy-Item -Recurse -LiteralPath 'skills/data-structure-report-make' -Destination $dest
```

**macOS / Linux**

```bash
dest="${CODEX_HOME:-$HOME/.codex}/skills"
mkdir -p "$dest"
cp -R skills/sql_report_make "$dest/sql-report-make"
cp -R skills/python-report-make "$dest/"
cp -R skills/data-structure-report-make "$dest/"
```

使用 Claude Code 或 DSH 时，将目标目录改为 `~/.claude/skills/` 或 `~/.dsh/skills/`。让助手重新发现技能后，在保存实验材料的工作区发起任务。

## 给助手的请求示例

**数据库**

> 用 $sql-report-make 按指导书做数据库报告。使用指定数据库验证每一题，把 SQL 和执行结果截图放在一起。截图里看得清的 SQL 不用再抄一遍。保留我改过的实验目的。

**Python**

> 用 $python-report-make 处理当前目录的实验。主问题和附题按原顺序写。先运行程序，再把伪代码、源码截图、运行结果和分析放在同一题下。文件题还要核对输出文件。

**数据结构**

> 用 $data-structure-report-make 写栈和队列实验报告。沿用我提供的封面，解释队列回绕时的判空与判满条件，配上关键循环及运行截图。只交 Word。

## 先试排一份报告

通过 ZIP 安装时，请按各技能的 `SKILL.md` 在技能目录运行示例。使用源码时，从仓库根目录运行下列命令。示例全用虚构材料，无需连接数据库、安装 IDE 或提供个人资料。

```bash
python skills/sql_report_make/scripts/make_sql_report.py skills/sql_report_make/examples/demo/config-example.json
python skills/python-report-make/scripts/make_report.py skills/python-report-make/examples/demo/config.json --draft
python skills/data-structure-report-make/scripts/make_report.py skills/data-structure-report-make/examples/demo/config.json --draft
```

成品在相应技能的 `examples/demo/out/` 中。SQL 示例演示从两个文件引用语句。Python 和数据结构的示例会标明待补的截图。命令行工具负责排版，不会自动执行作业、连接数据库、控制 IDE 或捏造结果。

### 换成自己的材料

1. 把所需的示例配置复制到仓库外的实验目录，按本次指导书填写题目、要求和分析。已有手改报告先备份，定点修改时以最新 Word 为准。
2. 在实际环境中运行并截图。用本地相对路径关联图片。多张截图按阅读顺序填写，长图按完整代码行拆分。不同题目的图片不要混用。
3. 选一个新的 `out` 路径。Python 和数据结构正式生成时去掉 `--draft`，补全图片并改写示例中的预期结果。SQL 生成器保留原有的同名覆盖行为。打开 Word，逐页检查截图清晰度、题号和分页。

| 课程 | 如何传入截图和模板 |
| --- | --- |
| SQL | Markdown 中单独一行写 `![](captures/query.png)`，表内外均可。图和 SQL 路径相对 Markdown。母本提供页面设置和样式，`<form>` 决定表格。参见[详细配置与故障排查](skills/sql_report_make/reference/排版规范.md)。 |
| Python | `source_images`、`result_images` 为相对配置文件的路径数组。可用 `programs` 组织一题多程序。母本只提供页面几何信息，新报告采用无外框正文。 |
| 数据结构 | `algorithms[].images` 放关键源码图，`results[].images` 放对应运行图。可选 `cover` 接受独立单节 Word 封面。路径相对配置文件。 |

**Python 源码归档**    在本地实验目录准备好已验收的程序和必要输入，按清单打包。以下命令仅演示收录一个虚构示例。需要输入文件时，在命令末尾追加相对源码目录的文件名。

```bash
python skills/python-report-make/scripts/pack_sources.py skills/python-report-make/examples/demo skills/python-report-make/examples/demo/out/source.zip readings.py
```

[MIT 许可](LICENSE)    [更新记录](CHANGELOG.md)
