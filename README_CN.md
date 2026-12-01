<div align="center">
  <img src="assets/brand/jist-lockup.png" width="420" alt="Jist 芥子" />
  <p><b>一门课，一页纸。</b></p>
  <p><a href="README.md">English</a> · 中文</p>
  <a href="https://github.com/JiaheGit/Jist/stargazers"><img src="https://img.shields.io/github/stars/JiaheGit/Jist?style=flat-square" alt="Stars"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-PolyForm%20Noncommercial-blue.svg?style=flat-square" alt="License"></a>
</div>

## Jist 是什么

**Jist**（读音同 gist）是一个 AI Skill，装在 Claude Code、Codex、Antigravity 这类 AI 编程助手里使用。它把你的课程笔记整理成一份高密度、可直接打印的考试 Cheat Sheet：Word（`.docx`）文件，A4 横向四栏，英文正文 6 pt，中文正文 5 pt。

名字取了两层意思。gist 是“要点”；**芥子**取自“芥子纳须弥”，一粒芥子能容下整座须弥山。Jist 想做的就是这件事：把一整门课的要点，收进一页纸。

**内容你说了算，杂活交给 Jist。** 它只用你自己的笔记。要删、要合并、要缩写，或者遇到看不清的地方，它都会先拿出具体方案，由你拍板；排版则由它主动搞定。

## 效果展示

<table>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-02.jpg" alt="精简"><br><b>精简</b><br><sub>68 页笔记 → 2 页 A4</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-03.jpg" alt="对比"><br><b>对比</b><br><sub>零散考点 → 一张对比表</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-04.jpg" alt="公式"><br><b>公式</b><br><sub>手写公式 → 可编辑公式</sub></td>
</tr>
<tr>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-05.jpg" alt="配图"><br><b>配图</b><br><sub>手绘草图 → 清晰配图</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-06.jpg" alt="打印"><br><b>打印</b><br><sub>黑白打印，重点照样分明</sub></td>
  <td align="center" width="33%"><img src="assets/showcase/zh-card-07.jpg" alt="实战"><br><b>实战</b><br><sub>A4 四栏 6 pt，密而不乱</sub></td>
</tr>
</table>

## 安装

**不懂技术？交给 AI 助手装。** 打开 Claude Code（或 Codex / Antigravity），发一句：

> 请阅读 https://raw.githubusercontent.com/JiaheGit/Jist/main/INSTALL.md ，帮我安装 Jist 这个 Cheat Sheet Skill

助手会先看看你的电脑还缺什么，每一步都用大白话解释，装任何东西前都会先征得你同意。

**会用终端？** 一条命令（需要 Node.js），三个助手一起装好：

```bash
npx skills add JiaheGit/Jist -a claude-code codex antigravity -g -y
```

之后用 `npx skills update -g -y` 更新。

<details>
<summary>其他安装方式</summary>

**以插件形式安装**（Skill 名会带前缀，比如 `/jist:jist`）：

```bash
# Claude Code（更新：claude plugin update jist）
/plugin marketplace add JiaheGit/Jist
/plugin install jist@jist

# Codex
codex plugin marketplace add JiaheGit/Jist
codex plugin add jist@jist
```

**手动安装**：把 `plugins/jist/skills/` 下的四个文件夹复制到助手的 Skill 目录（`~/.claude/skills/`、`~/.codex/skills/` 或 `~/.gemini/config/skills/`）。四个文件夹要放在一起，因为另外三个小 Skill 都要调用 `jist/` 里的引擎。

</details>

**电脑需要准备什么**
- **Python 3**，别的都不用装；如果已经装了 `numpy`，会顺带用上。
- **能打开 `.docx` 的软件**：Microsoft Word（效果最好）、WPS、Pages、LibreOffice 或 Google Docs 都行。
- **可选**：Mac 版 Microsoft Word，用来核对真实排版；没有也没关系，Jist 会用自己的长度模型估算。

## 怎么用

**能交给它什么。** Jist 支持三种输入：

| 输入 | 举例 | Jist 会怎么处理 |
| :--- | :--- | :--- |
| **1. 一份粗糙的 Word 草稿** | `统计复习.docx`：没排过版的笔记，里面有图有公式 | 读出文字、标题、图片（连同位置）和公式；你自己敲的 `# …` 或 `## …` 会当成写给 AI 的备注 |
| **2. 文字笔记 + 一个图片文件夹** | `notes.md` 加上 `slides/`：课件截图、课本页面、手写公式或草图的照片 | 逐张看图，把每张图放到对应的那段文字旁边 |
| **3. 在对话里补充** | “把这个公式加到*回归*那节下面”、随手贴进来的照片、从 AI 对话里复制的 LaTeX | 补到你正在做的 Cheat Sheet 里对应的位置 |

手上已经有做好的 Cheat Sheet？Jist 也可以只帮你重新标重点。

**最后拿到的：**一份 `.docx` 格式的 Cheat Sheet，页数由你定。

直接跟助手说就行，不用记命令：

- “帮我把这份复习笔记做成一页考试 Cheat Sheet（Word）。”
- “把 `notes.md` 和 `slides/` 里的截图做成两页 Cheat Sheet。”
- “Cheat Sheet 已经做好了，只帮我调一下 `final.docx` 的重点标记。”
- "Make a 1-page cheat sheet from `Stats_review.docx`."

| 语言 | 正文字号 | 支持情况 |
| :--- | :--- | :--- |
| 英文 | 6 pt | 完整支持 |
| 中文（简体 / 繁體） | 5 pt | 完整支持 |

生成的 Cheat Sheet 会保存在你当前的工作文件夹里。

## Jist 能做什么

分工很明确：**AI 助手**负责读懂和改写；**Jist 的说明**规定助手什么时候必须停下来问你；**Jist 的引擎**（`build.py`）负责测量和排版，同样的输入每次结果都一样。

| 功能 | 具体做什么 | 怎么把关 |
| :--- | :--- | :--- |
| **精简** | 先做不丢信息的压缩，再分批改写成笔记体，缩写只用你同意过的 | 每一步之后都估一次页数：原稿 → 压缩 → 缩写 → 成稿 |
| **对比** | 散落在各章的同类知识点，整理成紧凑的对比表 | 自动挑出占行最少的列宽（`table-fit`） |
| **公式** | 手写公式的照片、或从 AI 对话里复制的 LaTeX，变成可编辑的 Word 公式；看不清的符号会列出来问你 | 报出无法识别的 LaTeX（`math-scan`）；比较打成公式和保留图片各占几行（`transcribe-check`） |
| **配图** | 手绘的曲线、树状图、网络图重画成清晰的配图，每个标注都保留 | 测量打印后的字号和省下的行数（`redraw-check`）；生成原图和重绘图的对照页；你确认后才替换 |
| **图片** | 截图可以裁边、转成文字、拆分或缩放 | 逐张测量图里文字打印出来有多大，低于可读下限（英文 4.5 pt / 中文 5 pt）就提醒你 |
| **结构** | 改写之前，先检查章节顺序、重复内容和你写给 AI 的 `#` 备注 | `outline` 和 `redundancy` 找出问题；`reorder` 只调章节顺序，一个字都不改 |
| **页数** | 1 页、2 页、3 页……由你定 | 编辑时用长度模型估算；Mac 上有 Word 时，核对真实排版并补上栏底空白 |
| **打印** | 彩色版和黑白版都有；已经做好的 Cheat Sheet 可以只改重点标记 | 控制重点标记的数量，让真正的重点少而醒目 |
| **你来拍板** | 内容：每个决定都附具体方案，并指出它在你原文件里的位置，一整串方案可以一次回复；排版：Jist 主动处理，再向你汇报 | 回答的有效问题不够，就不会生成文件 |

纸上只印你的笔记，不加任何多余的东西。作者署名只写在 Word 的文件属性里（文件 → 信息 → 备注），不会印出来。

## 为什么做 Jist

本科那几年，每逢期中期末都要做一遍 Cheat Sheet，每次都让我很崩溃。大部分时间根本没花在课程内容上，而是耗在调格式上：表格错位、截图塞不下、一栏莫名其妙跑到第二页；剩下的时间，又在纠结每个知识点该怎么压缩。最头疼的是公式。我一直不会打公式，只能贴手写的照片，这些图又占掉了本来就不够用的地方。

后来我发现，真到考场上，我其实很少看这张纸。它真正的价值，在做的过程中就已经实现了：判断什么重要、删掉什么、理清知识点之间的联系。做 Cheat Sheet 本身就是一种学习，那张纸几乎只是副产品。

所以我想留下学习的部分，去掉受罪的部分。内容上的决定都留给你，排版的苦活由 Jist 接手，包括把手写公式和草图变成规整、紧凑的 Word 公式和配图。我做它，是为了帮自己撑过期末；希望它也能帮你撑过你的期末。

## 支持一下

- 如果 Jist 帮到了你，欢迎点个 Star，或者转给同学。
- 遇到问题、有新想法？欢迎提 Issue 或 Pull Request。

<details>
<summary>开发者说明</summary>

- Skill 说明在 [`plugins/jist/skills/jist/SKILL.md`](plugins/jist/skills/jist/SKILL.md)；排版语法见 [`CHEATSHEET.md`](plugins/jist/skills/jist/CHEATSHEET.md)。
- 引擎是一个只依赖标准库的 Python 脚本 `scripts/build.py`（加 `--help` 可以看到所有命令）。

</details>

## 许可证

[PolyForm Noncommercial 1.0.0](LICENSE)，版权所有 (c) 2026 Jiahe。

- **非商业用途免费：**个人学习、学生、学校、科研都可以用。可以修改 Jist，也可以分享（改过的或原版都行），但要附上许可证和版权声明。
- **不得售卖：**出售 Jist，或把它用在收费的产品或服务里，需要先征得我的同意，可以提 Issue 联系我。
- **不提供任何担保：**Jist 按现状提供。
