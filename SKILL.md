---
name: pragmatic-chinese-writing
description: >-
  务实中文学术/技术长文写作、去 AI 味微创改写与中文 PPT/口播写作审计一体化 Skill（V1.0）。
  统一两类高频中文表达模式并自动路由：
  (1) 模式 A（学术与务实长文写作）：面向中文期刊实证论文、中文综述与述评、硕博学位论文、学术专著章节、
  基金申请书、开题报告及技术与政策可行性分析报告；基于 7 篇真实中文实证与综述长文（正文 50,774 汉字、
  913 句、2,520 个逗号分句）校准，支持从提纲/数据/笔记起草，也支持对已有 `.docx`/`.md`/`.txt` 文稿做
  保字数（单节 <=±8%、全篇 <=±5%）、保引文域（Zotero/EndNote/NoteExpress/Mendeley）与保格式的微创改写并输出
  原生 Word 修订痕迹（`<w:del>/<w:ins>`），通过 `chinese_academic_audit.py` 与 `chinese_track_changes.py` 验收。
  (2) 模式 B（中文 PPT 与口播写作）：面向科研学术汇报（组会进展、文献精读、开题/中期/毕业答辩、
  学术会议口头报告、基金/项目评审）及通用务实工作汇报（方案评审、阶段复盘、总结汇报）；强制执行
  一页一结论、页内极简控字（35–95 字为主，硬上限 <=135）、眼耳严格分层（页内要点 vs 口播演讲备注）、
  主谓宾显性结论标题与克制数字，通过零依赖双输入（`.pptx` / Markdown）脚本 `chinese_ppt_audit.py` 验收。
  两模式共守说事实、讲条件、认边界、保留学科通用术语、硬拦截 AI 腔空话、大厂黑话、公文官话、
  生僻装腔动名词、正文破折号插句、概念引号滥用及内部代号/下划线变量串的底层底线，同时按体裁严格区分量化阈值。
  Use whenever the user asks to write, polish, de-AI, or audit Chinese academic/technical prose
  (中文论文写作、中文学术写作、中文论文润色、中文去AI味、务实学术风格、中文综述写作、学术专著、学位论文改写、
  基金本子润色、开题报告润色、可行性报告、中文正文体检) OR Chinese PPT slide outlines, slide copy,
  speaker scripts, and `.pptx`/Markdown decks (写中文PPT、PPT大纲、PPT文案、组会PPT、答辩PPT、文献汇报PPT、
  学术报告PPT、工作汇报PPT、PPT讲稿、PPT精简、PPT去AI味、PPT体检).
  Do NOT use for English manuscripts (use `human-plain-scientific-writing`), strict Word manuscript layout
  formatting (use `bopeng-manuscript-formatting-and-rules`), journal cover letters and blue-black Word responses
  to reviewers (use `bopeng-coverletter-and-response`), major-revision claim-boundary defense
  (use `calibrated-scientific-defense`), or Editage-style mechanical English `.docx` copyediting
  (use `scientific-editage-style`).
---

# Pragmatic Chinese Writing（务实中文写作一体化规范：长文 + PPT）

本 Skill 将 **务实中文学术/技术长文写作（Mode A）** 与 **务实中文 PPT 与口播写作（Mode B）** 统一为一套双模工作流与纯 Python 3.10+ 标准库零依赖审计工具链。

## 为什么合并，又为什么必须分模？

- **底层价值观完全一致**：无论写中文期刊论文、基金本子，还是写组会/答辩/工作汇报 PPT，好中文的核心都一样——**先亮硬事实和真问题，保留学科标准专业术语，用常见平实动词，把主语和动作写清，坦荡说明误差方向与适用边界，清除 AI 翻译腔、互联网大厂黑话、公文官话、生僻装腔动名词、正文破折号、滥用引号与内部代码变量串**。
- **体裁阈值必须严格分离**：长文需要完整论证链，逗号分句短（中位 20 字）而整句自然较长（中位 55 字），允许适量平实轻动词（`<= 8/千字`）和极少量术语引号（`<= 1.0/千字`）；PPT 服务 3 秒扫读与口头讲述，必须严控单页字数（`35–95` 字、硬上限 `<= 135`）、零引号、严禁名物化轻动词、要求显性主谓宾结论标题与眼耳分层。绝不把长文砍成 PPT 碎片，也绝不把 Word 段落直接贴进幻灯片。

---

## 自动路由与相邻 Skill 分工

收到请求后先按交付物形态路由到唯一模式（若用户同时要求“先把论文改顺，再整理成答辩 PPT”，则依次执行 Mode A -> Mode B）：

| 用户任务形态 | 自动路由 | 加载手册 | 强制验收脚本 |
|---|---|---|---|
| 中文期刊论文、综述、述评、学位论文、专著章节、基金申请书、开题报告、技术与政策可行性报告（起草 / 微创去 AI 味 / 正文体检） | **Mode A（学术与务实长文）** | [prose_situational_playbook.md](./references/prose_situational_playbook.md)<br>[prose_diction_and_rhythm.md](./references/prose_diction_and_rhythm.md) | [chinese_academic_audit.py](./scripts/chinese_academic_audit.py)<br>[chinese_track_changes.py](./scripts/chinese_track_changes.py) |
| 中文 PPT 大纲、逐页文案、演讲备注（Speaker Notes）、组会/文献/答辩/会议/基金/工作汇报、已有 `.pptx` 或 Markdown 逐页稿精简与体检 | **Mode B（中文 PPT 与口播）** | [ppt_deck_blueprints.md](./references/ppt_deck_blueprints.md)<br>[ppt_anti_bloat_and_plain_chinese.md](./references/ppt_anti_bloat_and_plain_chinese.md)<br>[ppt_slide_and_script_patterns.md](./references/ppt_slide_and_script_patterns.md) | [chinese_ppt_audit.py](./scripts/chinese_ppt_audit.py) |
| 英文科研论文平实化平滑与起草 | 移交 `human-plain-scientific-writing` | — | 英文保字数与引文保护链路 |
| Word 论文硬排版（字体行距、三线表、OMML 公式、APA 7 参考文献） | 移交 `bopeng-manuscript-formatting-and-rules` | — | 管版式排版，不改写中文文风 |
| 期刊初投信、返修信与蓝黑 Word 逐点审稿回复 | 移交 `bopeng-coverletter-and-response` | — | 管期刊往来信函与蓝黑 Word 排版 |
| 一审大修策略、审稿意见分诊与防御性主张边界校准 | 移交 `calibrated-scientific-defense` | — | 管审稿分诊与防过度让步 |
| 已有英文 `.docx` 的 Editage 机械校对（P001–P016） | 移交 `scientific-editage-style` | — | 严禁混淆起草与机械校对 |

---

## 两模式共守的 5 条底层红线

1. **保留学科标准术语，清除生僻装腔词与黑话**：`土壤呼吸、感热通量、净辐射、容重、生态系统、空间异质性、陆气耦合、显著性、相关性、交叉验证、敏感性分析、空间外推、系统误差、随机森林、广义加性模型` 等学科专业词原样保留；硬拦截 AI 套话（`值得注意的是、综上所述、填补空白、里程碑式`）、大厂黑话（`赋能、抓手、闭环、颗粒度、顶层设计、底层逻辑`）、公文官话（`全方位、立体化、提质增效、高质量落地`）及生僻装腔词（`凸显、彰显、阐释、厘清、剖析、掣肘、桎梏、视域、图景、脉络`）。
2. **严守证据与因果边界**：未做显著性检验不写“显著”；仅有相关或回归拟合时不用“揭示、证实、证明、驱动、主导、调控、决定”，写清相关方向、解释比例、对比对象、单位和样本量；主动说明局限、误差方向（高估/低估）和实操成本。
3. **零正文破折号插话，严控概念引号**：正文与幻灯片一律禁止用 `——`、`--` 插话（用括号或拆短句替代）；Mode A 成对引号 `<= 1.0/千字`（仅限新提术语、方法名或偶发类比），Mode B 页内与讲稿严格 `0` 引号。
4. **零内部代号与零下划线变量串**：正文、标题、图表说明、讲稿以及向作者汇报请示拍板时，严禁出现下划线代码变量或伪下标（如 `model_run_v2`、`wind_dir_raw`、`filter_v2`、`PlanB_v1`、`R_n`、`x_90`）及让读者猜密码本的短代号堆砌（如满篇 `M1/M2`、`S1–S6`），一律译成直观中文物理/业务名称或规范排版符号。
5. **事实与引文 100% 忠于原始素材**：绝不编造实验数值、样本量、文献年份、DOI 或页码；缺失数据统一标记 `[待核实: ...]`；修改未入版本库的文件一律另存副本，绝不覆盖源文件。

### 两模式量化阈值对照

| 管控维度 | Mode A（学术与务实长文） | Mode B（中文 PPT 与口播） |
|---|---|---|
| 核心长度标尺 | 逗号分句中位 `20` 字（超 `50` 字占比 `<= 12%`）；整句中位 `30–80` 字且 `CV >= 0.25` | 单页内容 `35–95` 字词（硬上限 `<= 135`）；要点 `2–4` 条（`<= 6` 行），每条 `<= 22` 字（上限 `36`） |
| 标题要求 | 清晰章节标题，按实证/综述/基金逻辑排布 | 必须为显性主谓宾结论标题（`<= 22` 字，硬上限 `26`），严禁空壳虚标题与无动词名词堆叠 |
| 轻动词政策 | 分级管控：`进行/存在/实现/开展` 合计 `<= 8.0/千字`，硬拦截臃肿套壳链 | 硬拦截名物化假动词（如 `进行系统估算`、`实现精准反演`），一律改直接主谓宾动词 |
| 引号与情绪标点 | 正文 `0` 破折号、`0` 反问/感叹号；成对引号 `<= 1.0/千字` | 页内与讲稿 `0` 引号、`0` 破折号 |
| 独有门禁 | `--before` 分节字数保持（单节 `<= ±8%`、全篇 `<= ±5%`）+ Word 引文域/样式/数字保护回滚 | 单页数字 `< 8` 个（原则 `<= 4` 个）、眼耳不复读校验、总讲稿按 `180–210` 字/分钟控时长 |
| 验收脚本 | `chinese_academic_audit.py` + `chinese_track_changes.py` | `chinese_ppt_audit.py`（支持 `.pptx` 纯标准库直读与 Markdown） |

---

## Mode A：学术与务实长文写作与微创改写（5 阶段流程）

### Mode A 的 6 条实证文风底色（50,774 汉字基线）
1. **短分句串长义，不堆套娃定语**：保持逗号分句中位 ~20 字（90% `<= 43` 字），`的` 字密度句均约 `1.88` 个（`<= 5.5` 个/百字），长短句错落（`CV >= 0.25`）。
2. **用行内紧凑编号替代八股排比**：列举并列原因、缺陷或展望优先用段内 `1) ……；2) ……；3) ……` 或 `① ……；② ……；③ ……`，禁用机械三件套 `首先……其次……最后……`。
3. **标点克制，用括号补事实**：正文零 `——` 插话、零反问 `？` 与感叹 `！`，补充单位、条件或边界直接进全角括号 `（……）`。
4. **先公道肯定再按条拆解硬伤，承认局限直接给误差方向**：批评前人先肯定适用前提，再用 `1) 2) 3)` 给具体缺陷；谈自身短板直接用 `必须指出`、`客观而言`，写明可能高估还是低估了什么。
5. **用平实常用动词，对轻动词分级管控而非机械清零**：放行自然简短的 `进行了定性评价`（四词合计 `<= 8.0/千字`），硬拦截 `对……进行了系统性深入分析` 等套壳链。
6. **学术讨论落脚实操与成本**：方法章交代为何排除某指标及测定难度；政策与技术分析算清技术成熟度、环境适应性、经济成本和评估可操作性四本账；结语不喊口号，给出 2–4 个具体研究方向。

### Mode A 阶段 1–5
- **阶段 1：锁定任务与文体档位**
  - 区分 **起草模式（Compose）** 与 **微创改写模式（Smooth，保原句骨架、保分节字数单节 `<= ±8%` / 全篇 `<= ±5%`、保 Zotero/EndNote/NoteExpress/Mendeley 引文域与 `参考文献` 节）**。
  - 确定 `--mode` 档位：`empirical`（实证研究论文）、`review`（综述/述评/专著）、`proposal`（基金申请书/开题报告/技术与政策可行性报告）。
- **阶段 2：按 8 大场景匹配务实话语套路**
  - 读取 [prose_situational_playbook.md](./references/prose_situational_playbook.md)：开篇立题 -> 评价前人 -> 解释公式与失效条件 -> 陈述实证结果与排序阈值 -> 坦承局限与误差方向 -> 交代排除某指标理由 -> 政策/技术成本账 -> 结语与同行倡议。
- **阶段 3：起草或短语尺度微创改写**
  - 读取 [prose_diction_and_rhythm.md](./references/prose_diction_and_rhythm.md)。改写已有文稿默认仅修改有问题的字词或短语；若需大段重构或字数变动超 `±8%`，先向用户说明原因与涉及段落再动手。处理 `.docx` 时生成 `{before, after, reason}` 修订清单交由 `chinese_track_changes.py` 生成原生修订副本。
- **阶段 4：强制脚本验收**
  ```bash
  # 审计中文长文（支持 .docx / .md / .txt，mode 可选 empirical | review | proposal）
  python <skill-dir>/scripts/chinese_academic_audit.py <draft.docx_or_md_or_txt> --mode empirical

  # 审计微创改写稿并校验分节字数漂移（单节 <= ±8%，全篇 <= ±5%）
  python <skill-dir>/scripts/chinese_academic_audit.py <revised.docx_or_md> --mode empirical --before <original.docx_or_md>

  # 对 Word 原稿施加原生修订（<w:del>/<w:ins>）并自动校验样式、引文域、参考文献与数字不变性（不合规自动回滚）
  python <skill-dir>/scripts/chinese_track_changes.py docx source.docx edits.json \
      --tracked source_tracked.docx --clean source_clean.docx --author "Pragmatic Chinese Editor"

  # 生成 Markdown / HTML 短语级修订对照与分节字数表
  python <skill-dir>/scripts/chinese_track_changes.py text before.md after.md --out diff_tracked.md
  ```
  逐条清除全部 `FAIL` 项并复查 `WARN` 项，复跑至 `STATUS: READY`（或仅留确有学术必要的极少数 `WARN` 并向用户明示）。
- **阶段 5：事实与边界终核**：核对数值/比较符号/样本量/引文零失真、证据边界不越界、无内部代号泄露，并如实汇报验收范围、输出副本路径与待核实项。

---

## Mode B：中文 PPT 内容写作、口播分层与体检（5 阶段流程）

### Mode B 的 9 条务实 PPT 铁律
1. **一页只讲一件事，页内严格控字**：内容页控制在 **35–95 字词单元**（硬上限 `<= 135`），要点 `2–4` 条（硬上限 `<= 6` 行），每条 `<= 22` 字（硬上限 `<= 36` 字）。
2. **眼耳严格分离**：页内放骨架（结论、核心对比词、关键拐点数、视觉锚点）；演讲备注放白话原理解释、取舍理由、数字背景与自然翻页衔接，严禁照念页面要点。
3. **结论型主谓宾人话标题（`<= 22` 字，硬上限 `<= 26` 字）**：采用 `主语 + 紧贴动词 + 宾语/结论`（如 `太阳辐射和风速决定白天蒸散趋势`、`增量改造方案成本低 60%，两周可上线`），严禁空壳虚标题（`研究背景 / 数据 / RESULT 1`）与无动词名词堆叠标题。
4. **严格克制数字与参数轰炸**：单页独立数据原则 `<= 4` 个（硬上限 `< 8` 个），单条要点 `<= 2` 个；逐层小数、逐区明细和设备型号一律下沉至示意图或 `<= 4 列 × 5 行` 极简小表。
5. **保留科研通用词，禁用生僻装腔词、AI 腔、大厂黑话、公文官话与三段连字符生造词**。
6. **主谓宾显性平铺，零疑难杂句、零引号、零破折号**：砍掉假动词名物化与介词连环套；单句最多 1 层转折或因果；演讲备注单句 `15–35` 字（硬上限 `<= 52` 字）；页内与讲稿 `0` 引号、`0` 破折号（闭区间 `0–20 cm` 与负号 `-0.54` 正常保留）。
7. **先定图表承载，再配文字**：每页写清 `图表与视觉承载`（主图类型、横纵轴、高亮焦点），避免纯文字页连续超过 2 页。
8. **直面边界、问题与反驳点**：科研汇报标清数据缺口与外推误差；工作汇报先报真实差值与根因，再给带成本/风险的行动方案。
9. **零内部代号、零下划线代码串（页内、讲稿与请示拍板同步禁止）**：绝不出现 `model_run_v2`、`wind_dir_raw`、`filter_v2`、`PlanB_v1`、`R_n` 伪下标或成片无直观含义的字母数字密码本。

### Mode B 阶段 1–5
- **阶段 1：锁定场景、时长、听众质疑与术语表**
  - 加载 [ppt_deck_blueprints.md](./references/ppt_deck_blueprints.md)，从 7 大场景（组会、文献精读、开题/中期/毕业答辩、学术会议、基金评审、方案评审、阶段复盘）选定骨架，按 **1.0–1.2 页/分钟** 反推页数上限，明确听众最可能质疑的 2–3 个问题、1 句核心结论（`<= 35` 字）和 `<= 5` 个锁定术语。
- **阶段 2：先排标题逻辑链（Headline Storyboard）**
  - 把所有内容页标题单独抽成清单连读，确认构成顺畅的 `问题 -> 做法 -> 证据 -> 局限/决策 -> 行动` 链条后再写要点。
- **阶段 3：眼耳分层起草**
  - 加载 [ppt_anti_bloat_and_plain_chinese.md](./references/ppt_anti_bloat_and_plain_chinese.md) 与 [ppt_slide_and_script_patterns.md](./references/ppt_slide_and_script_patterns.md)，按统一可解析 Markdown 结构成稿：
  ```markdown
  ## Slide 1 | [封面]
  ### 标题
  主标题（直接点明研究对象/汇报主题）
  ### 页内要点
  - 汇报人 / 场景 / 日期
  ### 演讲备注
  开场 2 句话：今天只讲清哪一个核心问题，预计用时几分钟。

  ## Slide 2 | [内容页-一图一结论]
  ### 结论标题
  直接给本页核心判断（<=22字，不用虚标题）
  ### 页内要点
  - 要点 1（<=22字，只留骨架词或至多 1–2 个锚点数字）
  - 要点 2（<=22字）
  - 要点 3（<=22字）
  ### 图表与视觉承载
  - 主视觉：图 X（横轴…，纵轴…；用红框/箭头标出关键拐点）
  ### 演讲备注
  口语化白话讲解（80–160 字）：先承接上一页，再带观众看图里哪条线，解释原因或取舍，最后自然引出下一页。
  ```
- **阶段 4：强制运行零依赖脚本体检**
  ```bash
  # 体检 Markdown 逐页稿或真实 PowerPoint (.pptx) 文件（纯标准库直读 .pptx，无需安装 python-pptx）
  python <skill-dir>/scripts/chinese_ppt_audit.py <draft.md_or_deck.pptx>

  # 输出 JSON 报告供程序化审校或存档
  python <skill-dir>/scripts/chinese_ppt_audit.py <draft.md_or_deck.pptx> --json-out ppt_audit.json
  ```
  逐条清除全部 `FAIL` 项并复查 `WARN` 项，复跑至 `STATUS: PASS`（或仅留确有业务必要的极少数 `WARN` 并向用户明示）。
- **阶段 5：终核与标题速览**：核对主谓宾与专业术语准确性、零内部代号与零下划线、事实与数字忠于素材、总演讲备注字数符合 **180–210 字/分钟** 预算，并在交付稿开头附上全部 `结论标题` 速览清单便于用户 15 秒审查逻辑主线。

---

## 配套手册与脚本索引

- **Mode A 手册**：[prose_situational_playbook.md](./references/prose_situational_playbook.md) · [prose_diction_and_rhythm.md](./references/prose_diction_and_rhythm.md)
- **Mode B 手册**：[ppt_deck_blueprints.md](./references/ppt_deck_blueprints.md) · [ppt_anti_bloat_and_plain_chinese.md](./references/ppt_anti_bloat_and_plain_chinese.md) · [ppt_slide_and_script_patterns.md](./references/ppt_slide_and_script_patterns.md)
- **零依赖 Python 3.10+ 工具链**：[chinese_academic_audit.py](./scripts/chinese_academic_audit.py) · [chinese_track_changes.py](./scripts/chinese_track_changes.py) · [chinese_ppt_audit.py](./scripts/chinese_ppt_audit.py)
