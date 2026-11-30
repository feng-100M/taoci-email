# taoci-email：保研/推免导师套磁与台账汇总 Skills

一套面向中文保研、推免（含夏令营、预推免、直博申请）场景的 AI Agent 配套 Skills，覆盖**个人档案结构化维护、导师方向核验与匹配推荐、首封套磁与二次跟进起草、本地 Excel 进度台账管理**全流程。

![全流程总览](assets/01-overview-flow.png)

## 核心能力一览

本项目由两个协同工作的 Skill 组成：

| Skill 名称 | 核心职责 | 本地依赖 |
|---|---|---|
| **`taoci-email`** | 将个人简历/自述内化为本地 `个人档案.md`（每次起草必读、信息变动实时同步更新）；核查导师官网研究方向并按 `60+40` 体系推荐排序；起草或修改首封套磁信、二次跟进信及邮件主题，执行终稿严格审查（**超过 3 位老师时自动整合并保存为一个结构化 `.md` 文档**）。 | 仅需 Python 标准库 |
| **`taoci-email-summary`** | 自动创建并维护 8 列《套磁邮件汇总.xlsx》台账（**登记即默认计为已发送 `+1`**、按学校自动分组配色、发送次数 `>=2` 自动橙黄高亮、修改前自动备份）；支持写完直接登记、截图识别补登与本机 163 邮箱按日期段只读同步。 | `openpyxl`、`filelock` |

---

## 一、快速入门：环境准备与引导安装

### 1. 前置环境
- **Git**（用于拉取与后续更新仓库）
- **Python 3.10 及以上**（确保本机已安装 Python）
- 支持 `SKILL.md` 的 AI Agent 客户端（如 **Codex**、**Claude Code**、**Antigravity**、**Cursor** 等）

> [!IMPORTANT]
> - **同级并排要求**：`taoci-email` 与 `taoci-email-summary` 必须并排放置在同一个 `skills` 目录下（台账模块会复用相邻 `taoci-email` 的本机配置）。
> - **C 盘与现有文件绝对安全红线**：安装与更新过程**仅允许向全局 `skills` 目录下的 `taoci-email` 和 `taoci-email-summary` 两个专属子文件夹写入文件**，严禁执行任何删除命令（`Remove-Item`、`rm`、`del` 等），严禁触碰、删除或改动 C 盘及 `skills` 目录下的任何其他已有技能与无关文件！

![安装部署指南](assets/02-install-guide.png)

### 2. 方式一：让 AI 自动帮你安装（推荐，零手动配置）

无需自己查找各客户端的隐藏目录或敲命令行——直接点击下方代码块右上角的复制按钮，**把这段话发给你的 AI Agent 助手**，它会在严格保护本机现有文件的前提下自动完成部署：

```text
请帮我从 https://github.com/feng-100M/taoci-email.git 添加套磁技能，并严格遵守以下文件安全红线：
1. 【安全红线】全程严禁在 C 盘或任何目录执行 Remove-Item、rm、del、rmdir 等任何删除命令，严禁触碰、修改或移动除本次两个目标技能文件夹以外的任何已有技能或无关文件！
2. 将仓库克隆到系统临时目录下的新建子文件夹，并执行 python -m pip install -r taoci-email-summary/requirements.txt 安装表格依赖；
3. 检测当前客户端使用的全局 skills 目录（如 ~/.agents/skills、~/.codex/skills 或 ~/.claude/skills），仅新建/定位该目录下的 taoci-email 和 taoci-email-summary 两个子文件夹，并将仓库内对应文件夹的内容直接复制进这两个子文件夹中（Windows 使用 Copy-Item -Path "<源>\taoci-email\*" -Destination "<skills目录>\taoci-email" -Recurse -Force，macOS/Linux 使用 cp -rf）；
4. 如需向客户端申请写入全局 skills 目录的权限，请将权限确认标题明确写为：“向全局 skills 目录添加 taoci-email 与 taoci-email-summary 套磁技能（仅写入这两个文件夹，绝不删除或改动任何其他文件）”；
5. 核对两个子文件夹下的 SKILL.md 已就位后告诉我结果，并提醒我开启新对话开始首次配置（不要运行任何删除临时目录的命令，交由系统自动回收）。
```

> [!TIP]
> 写入 C 盘用户主目录下的全局 `skills` 文件夹时，客户端会弹出一次权限确认提示（显示“添加 `taoci-email` 与 `taoci-email-summary` 套磁技能”），确认命令中无删除操作后点击 **「允许一次」** 即可；完成后**新开一个对话窗口**即可开始使用。

---

### 3. 方式二：手动命令行三步安装（备选）

如果你习惯自己在终端操作，以下命令仅创建并写入 `taoci-email` 和 `taoci-email-summary` 两个子目录，不会影响任何其他已有文件：

#### 第一步：克隆仓库并安装表格依赖

```bash
git clone https://github.com/feng-100M/taoci-email.git
cd taoci-email
python -m pip install -r taoci-email-summary/requirements.txt
```

#### 第二步：将两个 Skill 写入对应客户端的专属子目录

根据你日常使用的 AI 客户端，选择下方对应命令执行（**Windows PowerShell** 与 **macOS / Linux** 任选其一）：

- **通用 `.agents` 目录（Antigravity / Cursor 等支持 `.agents/skills` 的客户端）**
  ```powershell
  # Windows PowerShell（仅写入两个目标子文件夹，零删除操作）
  $dst = "$HOME\.agents\skills"
  New-Item -ItemType Directory -Force "$dst\taoci-email", "$dst\taoci-email-summary" | Out-Null
  Copy-Item -Path "taoci-email\*" -Destination "$dst\taoci-email" -Recurse -Force
  Copy-Item -Path "taoci-email-summary\*" -Destination "$dst\taoci-email-summary" -Recurse -Force
  ```
  ```bash
  # macOS / Linux
  mkdir -p ~/.agents/skills/taoci-email ~/.agents/skills/taoci-email-summary
  cp -rf taoci-email/. ~/.agents/skills/taoci-email/
  cp -rf taoci-email-summary/. ~/.agents/skills/taoci-email-summary/
  ```

- **Codex（`~/.codex/skills`）**
  ```powershell
  # Windows PowerShell（仅写入两个目标子文件夹，零删除操作）
  $dst = "$HOME\.codex\skills"
  New-Item -ItemType Directory -Force "$dst\taoci-email", "$dst\taoci-email-summary" | Out-Null
  Copy-Item -Path "taoci-email\*" -Destination "$dst\taoci-email" -Recurse -Force
  Copy-Item -Path "taoci-email-summary\*" -Destination "$dst\taoci-email-summary" -Recurse -Force
  ```
  ```bash
  # macOS / Linux
  mkdir -p ~/.codex/skills/taoci-email ~/.codex/skills/taoci-email-summary
  cp -rf taoci-email/. ~/.codex/skills/taoci-email/
  cp -rf taoci-email-summary/. ~/.codex/skills/taoci-email-summary/
  ```

- **Claude Code（`~/.claude/skills`）**
  ```powershell
  # Windows PowerShell（仅写入两个目标子文件夹，零删除操作）
  $dst = "$HOME\.claude\skills"
  New-Item -ItemType Directory -Force "$dst\taoci-email", "$dst\taoci-email-summary" | Out-Null
  Copy-Item -Path "taoci-email\*" -Destination "$dst\taoci-email" -Recurse -Force
  Copy-Item -Path "taoci-email-summary\*" -Destination "$dst\taoci-email-summary" -Recurse -Force
  ```
  ```bash
  # macOS / Linux
  mkdir -p ~/.claude/skills/taoci-email ~/.claude/skills/taoci-email-summary
  cp -rf taoci-email/. ~/.claude/skills/taoci-email/
  cp -rf taoci-email-summary/. ~/.claude/skills/taoci-email-summary/
  ```

> 也可以使用 Skills CLI 安装：`npx skills add https://github.com/feng-100M/taoci-email`（安装后仍建议执行一次 `python -m pip install openpyxl>=3.0.10 filelock>=3.9` 以启用本地 Excel 台账写入功能）。

#### 第三步：重启客户端或开启新会话
复制完成后，重启客户端或新建一个聊天窗口，输入套磁相关需求即可自动触发对应 Skill（支持 `$taoci-email` 的客户端也可显式输入 `$taoci-email` 调用）。

### 4. 后续版本更新
后续如需升级版本，同样可以直接对 AI 说：**“请从 `https://github.com/feng-100M/taoci-email.git` 拉取最新版本，仅将仓库内两个技能的内容覆盖复制进全局 skills 目录下的 `taoci-email` 和 `taoci-email-summary` 子文件夹（严禁执行任何删除命令，严禁触碰或改动其他任何已有技能与无关文件；权限确认写明：更新套磁技能）”**，或在原克隆目录执行 `git pull` 后重新运行上方复制命令。更新过程**不会覆盖或影响**你存放在个人资料目录中的《个人档案.md》与《套磁邮件汇总.xlsx》。

---

## 二、快速上手操作指南（可视化步骤）

### 步骤 1：首次配置与《个人档案.md》自动内化、实时同步

首次使用时无需手动编写任何配置文件。直接向 AI 发送你的简历（PDF / Word / 纯文本）或几句自我介绍，AI 会按顺序完成引导。

![首次配置与档案同步](assets/03-onboarding-profile.png)

**推荐首次开场话术（可直接复制修改）：**

```text
我准备开始保研套磁，这是我的个人简历（或个人情况介绍）。
请帮我整理个人档案，套磁资料保存在 D:\保研\导师联系 ，邮件使用默认模板。
```

**这一步会自动完成三件事：**
1. **内化生成结构化《个人档案.md》**：将零散的简历信息提炼为标准 Markdown 档案（涵盖基本信息、绩点排名、英语水平、掌握技能、荣誉奖项、项目经历、竞赛成果、研究兴趣关键词等），保存在你指定的资料目录中。
2. **确认邮件模板风格**：默认采用结构清晰、信息密度高的五模块自荐模板（可先预览以代名“祝尼魔”展示的示例版式）；若你有自己偏好的范信，也可直接发给 AI 提炼为专属个人模板。
3. **每次必读 + 变动实时同步**：
   - **每次起草必读**：此后每次新开对话写首封信、写跟进信或推荐导师前，AI 都会先读取你最新的《个人档案.md》，无需重复发简历。
   - **信息更新自动写回**：当你在后续任意对话中提到个人情况变化（例如：“我最新排名更新到 1/60 了”“刚拿到某比赛国二”“夏令营已顺利入面”“微信号换了”），AI 在用于当前草稿的同时，会自动合并更新本地《个人档案.md》。

---

### 步骤 2：筛选推荐导师、起草首封套磁信与二次跟进

配置完成后，即可直接发送目标学院师资页面链接、导师个人主页链接，或粘贴官网简介文本开始使用。

![推荐导师与起草套磁信](assets/04-drafting-and-review.png)

#### 常用操作指令模板

1. **院系导师筛选与推荐排序（`60分背景匹配 + 40分公开综合因素`，超过 3 位老师自动归档为一个 `.md` 文档）**
   ```text
   这是某大学自动化学院的师资主页链接：https://...
   请结合我的个人档案筛选所有方向有重合的老师，按匹配度排序并给出联系批次建议。
   ```
2. **起草首封套磁信（支持单人或分批起草，默认每批最多 10 位；超过 3 位老师自动合并保存为一个完整 `.md` 草稿文档）**
   ```text
   请给陈老师起草一封首封套磁信，这是老师的官方主页：https://...
   ```
3. **老师未回复，起草低压力二次跟进信**
   ```text
   一周前给陈老师发了首封套磁信还没收到回复，请结合老师主页近两年的代表性论文，帮我写一封简短得体的二次跟进邮件。
   ```
4. **仅生成或优化邮件标题**
   ```text
   请结合我的档案和这三位老师的研究方向，只帮我生成对应的套磁邮件主题。
   ```

#### 粘贴与发信前核查要点
- **推荐邮箱编辑器排版**：**宋体、五号（10.5pt）、1.5 倍行距**；粘贴纯文本正文后，将末尾署名、电话、微信与日期设为**右对齐**。
- **推荐附件形式**：优先将个人简历、成绩单及 1 页代表性项目说明按顺序合并为一份 PDF，命名为 `姓名-个人综合资料.pdf`（体积建议控制在 10MB 以内），并确保正文中提到的材料清单与实际上传的附件完全一致。

---

### 步骤 3：套磁进度汇总表（Excel）自动登记与维护

每次起草或改稿完成后，AI 会询问是否将其登记到汇总表中——**确认登记即默认视为已发送（发送次数自动 `+1`）**，你也可以随时通过截图或邮箱导入补充发信与回信记录。

![汇总登记与进度管理](assets/05-excel-summary.png)

#### 三种登记与同步方式

- **方式 A：起草后直接确认登记（默认即计为已发送，`+1`）**
  - 当 AI 询问“要不要登记到套磁邮件汇总表里？”时回复“登记”，即可自动建表或更新记录，**直接计为已发送**（新联系人发送次数记为 `1`，二次跟进登记后自动累加为 `2` 并高亮）。*（注：若你只是想提前存一份备选导师名单、暂未发信，可明确说明“仅存备选，次数记 0”。）*
- **方式 B：上传邮箱截图识别补登（已发送 / 导师回信）**
  - 直接把邮箱“已发送”或“收件箱回信”截图发给 AI，系统会自动提取信息、校验防重并更新发送次数或回信备注（同一封邮件重复确认不会重复累加）。
- **方式 C：本机 163 邮箱按日期段只读导入（可选）**
  - 如使用 163 邮箱套磁且开启了 IMAP，可在本机终端运行内置脚本按日期段汇总已发邮件与导师回信摘要（客户端授权码在本地终端隐藏输入，**绝不落盘保存**；已在对话中登记过的同主题邮件会自动关联，不会重复计数）：
    ```bash
    python -B -X utf8 ~/.agents/skills/taoci-email-summary/scripts/summarize_163_taoci.py --email example_user@163.com --start 2026-05-01 --end 2026-09-30
    ```

#### 台账特色保护机制
- **按学校自动分组配色**：同一所高校的导师自动使用统一浅色底纹，跨校对比一目了然。
- **多次联系自动高亮**：发送次数 `>= 2` 的单元格自动变为橙黄色加粗（`#FFD966`），方便掌控跟进节奏。
- **无损自动备份**：每次更新保存前，自动在同级 `备份/` 文件夹下生成带时间戳的历史快照。

---

## 三、仓库目录结构

```text
taoci-email/
├── assets/                          # README 可视化操作步骤配图
├── taoci-email/                     # 导师推荐与套磁信起草 Skill
│   ├── SKILL.md                     # 核心工作流、档案同步规则与免责说明
│   ├── agents/openai.yaml           # Agent 界面元数据
│   ├── references/                  # 默认模板、起草规范、推荐评分与终稿审查清单
│   │   ├── default-email.md         # 默认首封套磁信模板（含标题、正文、附件规范）
│   │   ├── email-formatting.md      # 首封、跟进、仅写主题与纯文本排版规范
│   │   ├── first-use.md             # 首次三步引导与《个人档案.md》结构及同步规则
│   │   ├── platform-notes.md        # 跨平台能力适配说明
│   │   ├── recommendation-rubric.md # 导师与方向推荐评分规范（60+40）
│   │   └── strict-review.md         # 交付前终稿严格审查清单
│   └── scripts/settings.py          # 本机路径与个人档案配置管理脚本
├── taoci-email-summary/             # 套磁邮件本地 Excel 台账登记 Skill
│   ├── SKILL.md                     # 台账登记规则与免责说明
│   ├── agents/openai.yaml           # Agent 界面元数据
│   ├── requirements.txt             # Python 依赖（openpyxl, filelock）
│   └── scripts/
│       ├── outreach_workbook.py     # 8 列工作簿幂等写入、备份与防重计数核心
│       ├── workbook_styles.py       # 学校分组调色板与样式填充逻辑
│       ├── audit_workbook_styles.py # 工作簿结构、重复项与配色只读校验工具
│       └── summarize_163_taoci.py   # 本机 163 邮箱 IMAP 指定日期段只读导入脚本
├── .gitignore                       # 忽略缓存、压缩包与用户本地隐私数据
├── LICENSE                          # MIT 开源许可协议
└── README.md                        # 快速上手操作与安装引导文档
```

---

## 四、常见问题（FAQ）

1. **想把默认模板换成我自己习惯的邮件写法，怎么改？**
   直接对 AI 说：“我想换用自己的套磁模板，这是我写好的一封范信：……”，AI 会提炼其结构与语气保存为你的个人模板，后续自动按你的风格起草（若参考他人范信，请先取得原作者同意并抹去姓名、电话、微信等个人信息）。想切回默认风格时说“切回默认套磁模板”即可。
2. **偶尔帮室友或同学改一封套磁信，会把我的《个人档案.md》覆盖掉吗？**
   不会。请先经对方同意或隐去敏感联系方式，并在对话中说明“帮同学一次性代写/修改这封信”，AI 只会使用本次提供的对方材料成稿，不会改动你本人的《个人档案.md》。
3. **之前把资料目录选在了移动硬盘，没插硬盘时报错怎么办？**
   工具内置离线保护，不会在原路径缺失时偷偷重建空目录覆盖配置。重新插上移动硬盘，或告诉 AI“把套磁资料目录改到 `D:\新路径`”即可安全迁移托管的档案与模板。
4. **我手动编辑过《套磁邮件汇总.xlsx》，怎么检查有没有重复行或格式问题？**
   直接在对话中让 AI“帮我核对一下套磁邮件汇总表的格式和重复项”，或运行 `audit_workbook_styles.py` 进行只读体检。

---

## 五、开源协议与免责声明

本项目基于 [MIT License](LICENSE) 开源发布。使用本项目（包括 `taoci-email`、`taoci-email-summary` 及其配套文档、模板与脚本）前，请阅读并知悉以下说明：

1. **学术诚信与材料真实性**
   - 本项目仅提供邮件版式参考、文字润色、公开网页信息整理与本地台账记录辅助，**不得用于捏造、篡改或夸大学业成绩、专业排名、推免/入营/入面资格、科研与项目经历、竞赛奖项或论文阅读经历**。
   - 文档与默认模板中的人物（如“祝尼魔”）、院校（如“星露谷大学”“示例大学”）、成绩、项目、奖项及占位联系方式均为虚构演示内容，仅用于展示书信结构与格式；正式起草时须由使用者本人替换为真实有效的信息。

2. **公开信息参考、名誉权保护与非录取承诺**
   - AI 整理的导师职称、研究方向、代表作、联系方式、匹配度评分及推荐排序，均基于当时可获取的公开信息或使用者提供的文本自动生成，可能存在信息滞后、页面改版、同名混淆或归纳偏差；非官方来源仅限中性培养风格参考，严禁用于搜集、编排或传播针对导师个人私德与未经证实的负面指控。
   - **生成的导师推荐报告（含 `.md` 归档文档）仅供使用者本人私下择导参考，严禁公开发布至社交平台、在交流群转发传播或用于任何商业售卖**。所有推荐结论与匹配分析均不构成任何高校或导师的招生名额承诺、入营/入面保证或录取意见；发送邮件前，请务必前往目标院校及导师官方主页核对最新信息。

3. **人工审核与自主发送责任**
   - 本项目仅生成可复制的纯文本草稿，**不会自动登录邮箱、不会代发或批量群发邮件**。
   - 每封邮件的收件人地址、导师称呼、邮件主题、正文措辞、附件文件及发送时机，均须由使用者本人在邮箱客户端逐项核对并手动操作发送。因未核对信息导致的错发、漏附/错附材料、格式异常、重复联系或其他影响申请的后果，由使用者自行承担。

4. **本地数据存储、隐藏表防泄密与第三方隐私保护**
   - 个人档案、自定义模板与套磁汇总 Excel 均保存在使用者自行指定的本机目录，本地脚本仅在本机读写文件，不包含外部上传或遥测逻辑；但在第三方 AI 客户端对话中输入材料时，相关文本传输受所选 AI 平台自身的隐私条款约束，**请勿在对话中输入身份证号、家庭住址、银行卡号、账号密码或邮箱授权码等高敏感信息**。
   - 上传他人范信或帮同学修改套磁信前，须先取得材料本人同意或隐去姓名、电话、微信号、学号等个人标识信息；请勿将含保密声明或未公开招生考核细节的导师私人回信直接发入云端对话或对外传播。
   - **Excel 隐藏工作表与历史备份防泄密提醒**：《套磁邮件汇总.xlsx》内部包含隐藏的 `登记凭据` 防重工作表及可选的 `更新记录`（含回信摘要）工作表，且资料目录下可能留存 `备份/` 历史快照与 `个人档案-*.md` 历史版本——**切勿仅清空可见主表后就将该 `.xlsx` 文件或资料目录作为“空白模板”分享给他人或上传至公开网络**。
   - `taoci-email-summary/scripts/summarize_163_taoci.py` 仅在使用者本机主动执行时通过标准 IMAP SSL 连接读取指定日期段邮件，客户端授权码采用终端隐藏输入且不写入磁盘。使用者应妥善保管授权码及本地文件，使用完毕后可随时在邮箱设置中关闭或重置授权码。

5. **按现状提供与合规使用（MIT License）**
   - 本项目按 [LICENSE](LICENSE) 协议“现状（AS IS）”提供，不对工具的适用性、连续可用性、解析无误性或特定升学结果作明示或暗示担保，亦不对使用或无法使用本项目引发的任何直接或间接损失承担责任。
   - 本项目仅供个人合法合规的升学联系与记录管理使用，严禁用于高频恶意爬取、发送垃圾邮件、商业推广、自动化骚扰或任何违反高校招生管理规定与法律法规的行为。
