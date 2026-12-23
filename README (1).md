# 黔南经济学院毕业论文格式 Skill

> 文档版本 v1.2 · 2026-12-23 · 若页面看不到这一行，说明你看到的是旧版本，请强制刷新（Ctrl+F5）。

把《贵州黔南经济学院本科毕业论文（设计）撰写规范》（附件9，24 页，含全部排版注记文本框）拆成**可执行的排版规则 + 三个可运行脚本**，让 AI 编程代理（Google Antigravity / Claude Code / Codex / Gemini CLI 等）直接产出合规的论文 `.docx`，也能对已有论文做格式体检。

- 适用：贵州黔南经济学院本科毕业论文（设计）
- 遵循标准：Agent Skills 开放标准（`SKILL.md` + `references/` + `scripts/`）
- 依赖：Python 3.9+、`python-docx`
- 体检能力：**主检 27 项 + 补检 6 项**，退出码可直接接 CI

## 它解决什么问题

| 痛点 | 本仓库的做法 |
| --- | --- |
| 24 页规范里参数散落在正文与文本框注记中，人肉核对极慢 | `references/01-参数总表.md` 把每个字号、行距、段距、缩进压成矩阵表 |
| 规范自身有 16 处前后不一致 / 旧模板残留 | `references/03-矛盾点与判定.md` 给出唯一判定，不用再猜 |
| 页码罗马→阿拉伯切换、三节分节最容易翻车 | `scripts/make_template.py` 直接生成正确的三节页码骨架 |
| 改完不知道对不对 | `check_format.py` 27 项主检 + `check_extra.py` 6 项补检 |

## 目录结构

```
.
├── AGENTS.md                       # 让代理自动加载本 skill 的常驻规则
├── README.md
├── PROMPT.md                       # 可直接粘贴的提示词
├── LICENSE
└── .agents/
    └── skills/
        └── qiannan-thesis-format/
            ├── SKILL.md            # 技能主文件（代理在这里读全量流程）
            ├── references/
            │   ├── 01-参数总表.md
            │   ├── 02-分部件排版细则.md
            │   ├── 03-矛盾点与判定.md
            │   └── 04-参考文献GB7714.md
            └── scripts/
                ├── make_template.py
                ├── check_format.py   # 27 项主检
                └── check_extra.py    # 6 项补检（主检之后跑）
```

## 安装

### 方式一：克隆到工作区（推荐）

```powershell
git clone https://github.com/qq2417514057-debug/qiannan-thesis-format.git
```

用 Antigravity 打开这个文件夹（或把它放进你的论文项目里），代理会自动发现 `.agents/skills/qiannan-thesis-format/`，写论文时自己按规范排版。

### 方式二：装成全局技能（所有项目可用）

```powershell
# Windows（PowerShell）
New-Item -ItemType Directory -Force "$env:USERPROFILE\.gemini\config\skills"
Copy-Item -Recurse .agents\skills\qiannan-thesis-format "$env:USERPROFILE\.gemini\config\skills\"
```

## 用法

### 1. 生成空白合规模板

```powershell
python .agents\skills\qiannan-thesis-format\scripts\make_template.py `
  -o 论文.docx `
  --mode humanities `
  --title "论文题目" `
  --en-title "Thesis Title" `
  --college 经济管理学院 --grade 2027届 `
  --major "你的专业" --en-major "Your Major" `
  --class-name "你的班级" `
  --author 李四 --en-author LI Si --student-id 2023123456 `
  --advisor 张三 --en-advisor ZHANG San --advisor-title 副教授 `
  --date "2027 年 5 月 20 日"
```

每行末尾的反引号是 PowerShell 的续行符，整段复制时别丢。参数逐个说明：

| 参数 | 含义 | 示例值 |
| --- | --- | --- |
| `-o` / `--output` | 输出文件路径 | `论文.docx` |
| `--mode` | 章节编号体系，见下表 | `humanities` |
| `--title` | 中文题目，≤25 汉字 | `论文题目` |
| `--en-title` | 外文题目，≤15 实词 | `Thesis Title` |
| `--college` | 学院 | `经济管理学院` |
| `--grade` | 届别 | `2027届` |
| `--major` / `--en-major` | 专业名称（中文 / 英文，须成对） | `你的专业` / `Your Major` |
| `--class-name` | 班级（写成 `--class` 会报参数错误） | `你的班级` |
| `--author` / `--en-author` | 学生姓名（中文 / 英文，须成对） | `李四` / `LI Si` |
| `--student-id` | 学号 | `2023123456` |
| `--advisor` / `--en-advisor` | 指导教师（两位用 `张三/李四`） | `张三` / `ZHANG San` |
| `--advisor-title` | 指导教师职称 | `副教授` |
| `--date` | 完成时间 | `2027 年 5 月 20 日` |

`--mode` 的两个取值：

| 值 | 章节编号 | 适用 |
| --- | --- | --- |
| `humanities` | `一、` / `（一）` / `1、` / `（1）` | 经管、文法类（本仓库论文属此类） |
| `science` | `1` / `1.1` / `1.1.1` | 理工类 |

> 中英文姓名、中英文题目必须成对对应（`李四` ↔ `LI Si`），否则封面与英文摘要页对不上，是硬伤。

### 2. 体检已有论文

```powershell
python .agents\skills\qiannan-thesis-format\scripts\check_format.py 论文.docx
python .agents\skills\qiannan-thesis-format\scripts\check_extra.py 论文.docx
```

两个脚本都输出 `[通过] / [警告] / [不通过]` 清单：

| 退出码 | 含义 |
| --- | --- |
| `0` | 无 `不通过`（允许警告） |
| `1` | 存在 `不通过` 项 |
| `2` | 文件读不了（路径错 / 不是 docx） |

`check_extra.py --strict` 让警告也返回非零，接入 CI 时更严。

### 3. 让代理直接排版或整改

用自然语言即可触发，提示词见 `PROMPT.md`。

## 主检 27 项覆盖什么

| 分类 | 内容 |
| --- | --- |
| 页面设置 | 纸型 A4、页边距（上 3.5 / 下 2.5 / 左右 2.5 cm）、页眉页脚距边界 1.5 cm，逐节核对 |
| 分节与页眉页码 | 三节结构、封面无页眉无页码、前置大写罗马、正文阿拉伯从 1 起、页眉文字与字体 |
| 样式与正文 | Normal 与标题 1-3 的字体字号行距段距、正文首行缩进 2 字符、取消网格对齐、章间分页符 |
| 结构与字数 | 遗留批注与旧校名清理、必需部件齐全、目录 TOC 域、中英文题目字数、摘要 300—600 字、关键词个数与分隔 |
| 图表与三线表 | 图名位置与「图2.1　题名」形态、表名位置、三线表线宽（1.5 / 1 / 1.5 磅、无竖线）、表行高 0.8 cm、表内五号居中 |
| 参考文献与引用 | 篇数 ≥15、期刊 ≥5、含外文、条目字体不缩进、正文引用上标 |

## 补检 6 项（check_extra.py）

| 检查项 | 抓什么 |
| --- | --- |
| 图编号 唯一性 / 连续性 | 重复、章内跳号、首编号不是 `.1`、章号倒序 |
| 表编号 唯一性 / 连续性 | 同上 |
| 参考文献编号 | 缺号、重复、超出、未按引用递增 |
| 摘要洁净度 | 摘要里混入图表公式编号或 `[1]` 文献标注 |
| 关键词分隔 | 逗号或顿号、缺全角分号、分号后空格、末尾标点、个数不在 3—5 |
| 目录域层级 | `\o "1-4"` 这类多抓一级 |

## 格式速查

| 项 | 值 |
| --- | --- |
| 纸型 / 边距 | A4；上 3.5，下 2.5，左 2.5，右 2.5 cm；页眉页脚距边 1.5 cm |
| 正文 | 宋体 / Times New Roman，小四 12pt，多倍行距 1.25，段前段后 0，首行缩进 2 字符，取消网格对齐 |
| 标题 1/2/3 | 黑体 小三 15 / 四号 14 / 小四 12；1.5 倍行距；段后 12 / 0 / 0 磅；标题 1 居中且每章另起一页 |
| 页眉 | 贵州黔南经济学院本科毕业论文（设计），宋体五号居中 |
| 页码 | 页脚居中，TNR 小五；前置大写罗马 I 起，正文阿拉伯 1 起，封面不编 |
| 摘要 | 300—600 字，1 页内；「摘要」黑体小四居左；关键词 3—5 个，全角分号 |
| 图 / 表 | 图名在图下、表名在表上，黑体五号居中；紧排编号 + 1 个全角空格 + 题名（`图2.1　题名`）；三线表 1.5 / 1 / 1.5 磅无竖线，表内五号 |
| 参考文献 | ≥15 篇、期刊 ≥5、含外文；条目宋体五号不缩进；正文上标 `[1]` 小五 |
| 题目 | 中文 ≤25 汉字，外文 ≤15 实词 |

更细的见 `references/01-参数总表.md`。

## 已内置判定的 16 处规范矛盾

例如：页眉写「毕业论文（设计）」还是「毕业设计（论文）」、英文关键词分号后要不要空格、绪论标题中间空几格、摘要页残留的「贵州财经大学商务学院」字样、图名表名段后留几行、页码字体用宋体还是 Times New Roman。每条都给了唯一判定与依据，详见 `references/03-矛盾点与判定.md`。

## 兼容性

- Word 2016+ / WPS / LibreOffice 均可打开生成的文件
- 目录是标准 TOC 域，打开后在 Word 里 `Ctrl+A` 再 `F9` 更新出真实条目与页码
- 封面校徽图片需自行插入（学校未提供图片文件，应使用官方版本）
- Windows / macOS / Linux 通用，无字体文件依赖（字体按中文标准名写入）

## 免责声明

本仓库规则整理自学校公开的撰写规范，**不替代学校最新文件**。若学校发布新版规范，请以新版为准，并按 `references/` 的结构同步更新。论文内容、数据与学术诚信责任由作者自负。

## License

MIT

> （注：部分内容由豆包 AI 生成）