<div align="center">
  <img src="assets/brand/jist-lockup.png" width="420" alt="Jist 芥子" />
  <p><b>一门课，一页纸。</b></p>
  <p><a href="README.md">English</a> · 中文</p>
  <a href="https://github.com/JiaheGit/Jist/stargazers"><img src="https://img.shields.io/github/stars/JiaheGit/Jist?style=flat-square" alt="Stars"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-PolyForm%20Noncommercial-blue.svg?style=flat-square" alt="License"></a>
</div>

## 为什么叫 Jist

**Jist**（读作 gist）是一个给 AI 编程助手（Claude Code、Codex、Antigravity）用的技能：把你的课程笔记做成一份高密度、可打印的考试小抄——Microsoft Word（`.docx`）文件，A4 横向，4 栏，英文 6 号字 / 中文 5 号字。

名字有两层意思。*gist* 是“要点、精髓”；**芥子**出自“芥子纳须弥”，一粒小小的芥子，装得下一整座须弥山。这正是它要做的事：把一整门课的要点，装进一页小小的纸。

**小抄上放什么由你决定，繁琐的部分交给 Jist。** 它只用你自己的笔记；删减、合并、缩写或猜测任何内容之前，都会先给你一个具体方案，由你同意或修改；排版它自己搞定。

## 效果展示

<table>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-02.jpg" alt="浓缩"><br><b>浓缩</b><br><sub>68 页草稿 → 2 页 A4</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-03.jpg" alt="对比"><br><b>对比</b><br><sub>零散知识点 → 一张表</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-04.jpg" alt="公式"><br><b>公式</b><br><sub>手写公式 → Word 公式</sub></td>
</tr>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-05.jpg" alt="手绘"><br><b>手绘</b><br><sub>草图 → 清晰的图</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-06.jpg" alt="打印"><br><b>打印</b><br><sub>彩色或黑白都清楚</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-07.jpg" alt="实战"><br><b>实战</b><br><sub>为我自己的期末而做</sub></td>
</tr>
</table>

## 安装

**不熟悉技术？让 AI 助手帮你装。** 打开 Claude Code（或 Codex / Antigravity），发送：

> 请阅读 https://raw.githubusercontent.com/JiaheGit/Jist/main/INSTALL.md ，帮我安装 Jist 考试小抄技能

助手会检查你的电脑缺什么，用通俗的话解释每一步，安装任何东西之前都会先问你。

**会用终端？** 一条命令（需要 Node.js），同时装到三个助手：

```bash
npx skills add JiaheGit/Jist -a claude-code codex antigravity -g -y
```

以后用 `npx skills update -g -y` 更新。

<details>
<summary>其他安装方式</summary>

**作为插件安装**（技能名会带前缀，例如 `/jist:jist`）：

```bash
# Claude Code（更新：claude plugin update jist）
/plugin marketplace add JiaheGit/Jist
/plugin install jist@jist

# Codex
codex plugin marketplace add JiaheGit/Jist
codex plugin add jist@jist
```

**手动安装**：把 `plugins/jist/skills/` 里的四个文件夹复制到助手的技能目录（`~/.claude/skills/`、`~/.codex/skills/` 或 `~/.gemini/config/skills/`），四个放在一起：另外三个小技能会用到 `jist/` 里的引擎。

</details>

**电脑需要什么**
- **Python 3**，不用再装别的；如果已经有 `numpy` 会顺便用上。
- **能打开 `.docx` 的软件**：Microsoft Word（最好）、WPS、Pages、LibreOffice 或 Google Docs。
- **可选**：Mac 上的 Microsoft Word，用来检查真实排版；没有的话，Jist 用自己的长度模型估算。

## 怎么用

**你可以给它什么。** Jist 为三种输入而设计：

| 输入 | 例子 | Jist 怎么处理 |
| :--- | :--- | :--- |
| **1. 一份粗糙的 Word 草稿** | `统计复习.docx`：没排版的笔记，带图片和公式 | 读取文字、标题、图片（连同位置）和公式；你自己打的 `# …` 或 `## …` 会被当作写给 AI 的备注 |
| **2. 文本笔记 + 一个图片文件夹** | `notes.md` 加 `slides/`：课件截图、课本页、手写公式或草图的照片 | 逐张看图，放到它所属的那段文字旁边 |
| **3. 对话里的补充** | “把这个公式加到*回归*下面”、一张贴进来的照片、从 AI 聊天复制的 LaTeX | 加到你正在做的小抄的对应位置 |

已经有写好的小抄？Jist 也可以只帮你调整重点标记。

**你拿到的：**一份 `.docx` 小抄，页数由你定。

直接跟助手说就行，不需要斜杠命令：

- “帮我把这份复习笔记做成一页考试小抄（Word）。”
- “把 `notes.md` 和 `slides/` 里的截图做成两页小抄。”
- “小抄已经做好了，只帮我调整 `final.docx` 的高亮。”
- "Make a 1-page cheat sheet from `Stats_review.docx`."

| 语言 | 正文字号 | 支持程度 |
| :--- | :--- | :--- |
| 英文 | 6 号 | 完整 |
| 中文（简体 / 繁體） | 5 号 | 完整 |

小抄会保存在你当前工作的文件夹里。

## Jist 能做什么

分工很清楚：**AI 助手**负责阅读、理解和改写；**Jist 的说明书**规定它什么时候必须停下来问你；**Jist 的引擎**（`build.py`）负责测量和排版，每次结果都一样。

| 功能 | 做什么 | 怎么检查 |
| :--- | :--- | :--- |
| **浓缩** | 先做不丢信息的精简，再分批改写成笔记体，最后只用你同意的缩写 | 每一步之后都估算页数：原稿 → 精简 → 缩写 → 成稿 |
| **对比** | 散落在各讲的知识点，整理成紧凑的对比表 | 自动选出占行最少的列宽（`table-fit`） |
| **公式** | 手写公式的照片、或从 AI 聊天里复制的 LaTeX，变成可编辑的 Word 公式；看不清的符号会列出来问你 | 报告无法识别的 LaTeX（`math-scan`）；比较“打字 vs 图片”各占几行（`transcribe-check`） |
| **手绘** | 手绘的图、树、网络重画成清晰的图，每个标注都保留 | 测量打印后的字号和省下的行数（`redraw-check`）；生成原图与重绘的对比页；你确认后才替换 |
| **图片** | 截图会被裁边、转成文字、拆分或调整大小 | 逐张测量图中文字打印后的字号，低于可读下限（英文 4.5 号 / 中文 5 号）就提醒 |
| **结构** | 改写之前先检查讲次顺序、重复内容，以及你写给 AI 的 `#` 备注 | `outline` 和 `redundancy` 找出问题；`reorder` 移动章节但一个字不改 |
| **页数** | 你决定 1、2、3……页 A4 | 编辑时用长度模型估算；Mac 上有 Word 时检查真实排版并填补栏底空白 |
| **打印** | 彩色版和黑白版；已经做好的小抄可以只改高亮 | 检查高亮的数量，让重点保持“少而醒目” |
| **你说了算** | 内容：每个决定都附具体方案，并指出在你原文件里的位置，一整列方案可以一次回复；排版：Jist 主动处理并汇报 | 没有回答足够多的真实问题，生成步骤会拒绝运行 |

小抄上只印你的笔记。作者署名只写在 Word 文件属性里（文件 → 信息 → 备注），不会印在纸上。

## 背景

本科的时候，每次期中、期末都要做小抄，这让我非常崩溃。大部分时间根本没花在课程本身上，而是花在修格式上——表格错位、截图塞不下、某一栏挤到了第二页——还有纠结每个知识点该怎么压缩。公式最痛苦：我一直不会打公式，只能贴手写公式的照片，这些图片占掉了本来就不够的空间。

后来我发现了一件事：真正考试的时候，我几乎不怎么看小抄。真正的价值在做小抄的过程里就已经发生了——决定什么重要、删掉什么、看清知识点之间的联系。做小抄是一种学习方式，那张纸几乎只是副产品。

所以我想留下学习的部分，去掉受折磨的部分。Jist 把每一个内容上的决定都留给你，自己接手排版的苦活，包括把手写公式和草图变成规整、紧凑的 Word 公式和插图。我做它，是为了帮自己熬过期末；也希望它能帮你熬过你的期末。

## 支持

- 如果 Jist 帮到了你，欢迎点个 Star，或者分享给同学。
- 遇到问题或有想法？欢迎提 Issue 或 Pull Request。

<details>
<summary>开发者说明</summary>

- 技能说明在 [`plugins/jist/skills/jist/SKILL.md`](plugins/jist/skills/jist/SKILL.md)；排版语法在 [`CHEATSHEET.md`](plugins/jist/skills/jist/CHEATSHEET.md)。
- 引擎是一个只用标准库的 Python 脚本 `scripts/build.py`（加 `--help` 查看命令）。

</details>

## 许可证

[PolyForm Noncommercial 1.0.0](LICENSE)
