---
name: academic-ppt-studio
description: 零AI味科研学术汇报与答辩PPT工作站（支持论文PDF精读组会、国自然/青年人才项目答辩、学位答辩、自定义学校母版继承、自动科研算图与配套逐页讲稿）。当用户要求制作学术PPT、文献汇报PPT、答辩PPT或优化科研幻灯片时激活。
---

# Academic PPT Studio · 科研汇报多角色工作流插件 (Commercial Edition)

本插件所有底层排版渲染、学校母版无损继承、300 DPI 科研算图及八维学术质量审查均由原生二进制引擎 `bin/aps-core.exe` 执行。请严格按以下 5 步标准流程调用引擎（所有调用均在本地运行，零外部 API 泄露）。

> **核心引擎执行红线（强制遵守）**：
> 1. **严禁绕过引擎自写 PPTX**：所有幻灯片构建、自定义 `.pptx` 母版继承与排版调整**必须且只能**通过修改 `deck_spec.json` 并调用 `aps-core.exe render` 输出；**严禁在任何情况下自行编写 `python-pptx`、COM 或其他脚本直接创建、拼装或覆写 `.pptx` 文件**。
> 2. **原论文图表强制优先与真实性保护（硬配额！）**：凡输入为 PDF 论文，**必须**执行 `extract-pdf` 并通读 `extracted/paper_digest.json` 中的图注清单，**至少精选并直接嵌入 4–6 张原论文核心图**（框架图/架构图、机理示意图、定性视觉对比图、ROC/PR 或消融曲线等），严禁只放引擎自绘柱状图或纯文字卡片敷衍了事（`audit` G10 门禁会强制拦截 0 原图稿件！）；且原论文实验图严禁改色重绘篡改，仅对论文中无图的纯数据表格或文字流程补充 `auto_chart` / `data_table` / `chart_plus_table`。
> 3. **大屏配置与讲稿深度强制兜底**：制作前必须调用 `read-config` 读取用户在右侧大屏锁定的场景、风格、轮数与模板；**无论用户在聊天框输入的提示词多么简短（例如只说“写个说明”），只要大屏/任务为学术汇报，就必须产出 12–16 页深度学术汇报，且每页 `speaker_notes` 必须达到 80–200 字完整口播词，并必出独立 `逐页口播讲稿_含时间轴与导师Q&A.md`**。

---

## Step 0 · 启动交互引导（侧边大屏“点菜配置” × 聊天框“素材投喂”双端协同）

收到用户的 PPT 制作请求后，先运行一次风格与授权查询：
```powershell
"<SKILL_DIR>/bin/aps-core.exe" styles
```
- **自定义章节与导师要求截图最高优先级**：若用户直接提供了汇报章节顺序（如“背景→痛点→现有研究→Framework→Methods→Exp→Conclusion”）或上传了导师要求截图，AI 必须 **100% 严格按用户/截图指定的章节结构与顺序**编排 `slides`，绝不擅自增删或套用死板固定章节。
- **双端协同启动策略（避免用户抓瞎！）**：
  - 若用户**尚未明确全部偏好**（风格/模板/篇章页/轮数），可先初始化工作区并拉起右侧白色工作流大屏（内置「🍽 学术汇报点菜配置台」），同时在**聊天框**给用户发出清晰直观的双端操作指引：
    1. **在右侧大屏“点菜”**：点选汇报场景、4 套零 AI 味设计语言（清朗科研标准风 / 顶刊极简留白风 / 基金答辩结构风 / 现代白卡网格风）、3 套篇章页样式（全局目录高亮 / 极简居中水印 / 经典左色块）、精修轮数（1/2/3 轮）、历史模板池或内置配色，支持**一键保存为常用预设**，选完点击「✅ 确认配置（同步给 AI）」；
    2. **在左侧聊天框直接投喂素材**：直接拖入/上传论文 PDF、`@` 本地 `.pptx` 模板路径、上传导师要求截图、上传想放进 PPT 的本地实验图/架构图，或直接口头回复“按配置开始”/“直接用默认配置做”。
  - 当用户确认配置后，调用 `read-config` 读取用户在大屏勾选的结果，并将 `design_theme`、`divider_style`、`rounds`、`template_pptx`、`custom_outline` 写入 `deck_spec.json`：
    ```powershell
    "<SKILL_DIR>/bin/aps-core.exe" read-config "<WORKDIR>"
    ```
  - *提示*：免费体验版可完整运行大屏并无水印导出前 4 页；如需解锁全套无水印导出，随时可在大屏右上角输入激活码（或执行 `aps-core.exe activate <激活码>`）。若 `styles` 返回了 `update_notice` 新版本提示，顺带提醒用户可在大屏顶部一键秒级热更。

---

## Step 1 · 第一时间唤起白色实时工作流大屏（必做！）

一旦用户确认选项（或需要先唤起大屏供用户“点菜”配置），**第一条指令必须立即执行 `init`**（引擎会自动复用或热接管本地 `18765` 端口大屏，大屏右上角内置「⏻ 关闭大屏」按钮可随时一键关闭服务）：
- **若当前运行在带内置侧边浏览器/网页预览的桌面 Agent 客户端（包括 Antigravity、Codex Desktop App、Cursor Agent 等）**：
  1. **严禁弹出系统默认浏览器！** 执行 `init` 和 `serve-hud` 时**必须始终加上 `--no-open`**；
  2. 先同步执行 `init ... --no-open`，随后检查 `http://127.0.0.1:18765/api/ping` 是否存活；若子进程被沙箱回收，**必须以持久后台任务（`IsDaemon: true` / background shell）显式运行** `"<SKILL_DIR>/bin/aps-core.exe" serve-hud "<WORKDIR>/workflow_state.json" --no-open`；
  3. 确认 `18765` 端口存活后，**默认直接在客户端内置侧边浏览器 / 网页预览面板中打开 `http://127.0.0.1:18765/`**（绝不调用系统默认浏览器弹窗；用户用完点大屏右上角「⏻ 关闭大屏」即可优雅退出）。
- **仅当运行在无内置浏览器的纯 CLI 终端（如独立 PowerShell 里的 Claude Code CLI）**：才允许不加 `--no-open`，由引擎自动在系统默认浏览器弹出白色实时工作流大屏。

```powershell
# 使用内置色板时（Antigravity 环境加 --no-open 并用侧边浏览器打开 hud_url；按用户所选轮数传入 --rounds）：
"<SKILL_DIR>/bin/aps-core.exe" init "<WORKDIR>" --title "<汇报标题>" --scenario "<场景名>" --style "<STYLE_ID>" --rounds <ROUNDS>

# 用户提供了自定义 .pptx 模板时：
"<SKILL_DIR>/bin/aps-core.exe" init "<WORKDIR>" --title "<汇报标题>" --scenario "<场景名>" --template "<USER_TEMPLATE_PPTX>" --rounds <ROUNDS>
```

---

## Step 2 · 解构论文 PDF 与规划“页页有图”极简大纲

1. 若输入为 PDF 论文，调用引擎提取文本与原图：
   ```powershell
   "<SKILL_DIR>/bin/aps-core.exe" extract-pdf "<PAPER_PDF>" "<WORKDIR>/extracted"
   "<SKILL_DIR>/bin/aps-core.exe" step "<WORKDIR>" --stage 2 --status done --note "已完成文献解构与高清原图提取"
   ```
2. **核心内容编排规范（强制遵守，否则 `audit` 门禁将拦截退回）**：
   - **精炼但不空洞（杜绝 2 字空卡片！）**：页面仅保留直观图表 + 高信息密度硬核短句（非表格单页建议 **45–90 汉字**，多卡片/双图页允许至 **110 汉字**）；**严禁为了凑少字数只写 2–4 个字的干瘪词（如“强假设”“免跨图”）导致卡片下方 70% 空白**！每个卡片/要点栏应写 3–4 条凝练短语（每条 8–16 字，含关键机理词或定量数字）；详细推导、逐图细节解读与过渡衔接全部写入每页的 `speaker_notes`（每页 **80–200 字**）及独立讲稿 `.md`。
   - **原论文图表优先 + 页页有视觉支撑**：除封面（`ncc_cover`）、篇章页（`ncc_section_divider`）、封底（`ncc_closing`）外，每一页内容页必须包含视觉证据；凡 PDF 提取出原图时，**优先将论文的框架图、原理图、定性对比图、曲线图直接铺进 `top_takeaways_bottom_chart` / `hero_figure` / `dual_figure` / `left_logic_right_visual`**（全册至少 4–6 张原论文图），再辅以 `data_table`、`chart_plus_table`、`formula_method` 与 `auto_chart`。
   - **顶层差异化设计语言与篇章页配置（写在 `deck_spec.json` 顶层）**：
     - `"design_theme"`：`"academic_clean"`（清朗科研标准风，默认）| `"journal_minimal"`（顶刊极简留白风）| `"grant_structured"`（基金答辩结构风）| `"bento_card"`（现代白卡网格风）——全部坚持零 AI 味清朗学术质感；
     - `"divider_style"`：`"toc_highlight"`（全局目录高亮当前章，推荐）| `"minimal_watermark"`（极简居中水印数字）| `"left_block"`（经典左色块编号）。
   - **核心数学公式自主摘取原则（非教条、由 AI 判断）**：AI 精读论文后，自主判断是否存在**支撑核心机理的关键公式**（综述/临床统计论文可 0 公式；算法/理论论文应主动摘出最核心的 2–4 条公式，跳过常规基础定义），在首轮编写 `deck_spec.json` 时直接交给 EXE 一次渲染到位：
     - **形态 A · 图文页内嵌公式条（优先推荐）**：在 `hero_figure` 等图文页直接加可选字段 `"formula": "$C_l = D_l + \\tanh(\\gamma_l) R_l$"`，EXE 自动在图旁顶部渲染紧凑 300 DPI 公式条，实现“架构图 + 核心公式 + 要点”同页共生；
     - **形态 B · 独立多公式推导页**：需要集中讲解 2–3 条联动公式（如多目标联合损失或迭代更新准则）时，选用 `formula_method`。
   - **版式按图宽高比动态交替（禁止连续 3 页使用同一版式）**：
     - `ncc_cover`：`{"layout":"ncc_cover", "badge":"期刊/场景", "title":"主标题", "subtitle":"英文/副标", "presenter":"汇报人", "affiliation":"单位"}`
     - `ncc_section_divider`：`{"layout":"ncc_section_divider", "part_num":"01", "title":"篇章名", "subtitle":"English Subtitle"}`
     - `top_takeaways_bottom_chart`（适合宽幅图/超宽热力图）：`{"layout":"top_takeaways_bottom_chart", "section":"PART 01", "title":"完整结论句标题", "takeaways":["单行核心定量结论(**$771.5B**)"], "figure_path":"...", "bottom_note":"超宽图可选底部解读条", "citation":"..."}`
     - `hero_figure`（适合竖图/方图）：`{"layout":"hero_figure", "section":"PART 01", "title":"完整结论句标题", "figure_path":"...", "bullets":["短词1 **数字**", "短词2 **数字**", "短词3"], "citation":"..."}`
     - `left_logic_right_visual`（左因果框右图，镜像交替）：`{"layout":"left_logic_right_visual", "section":"PART 01", "title":"...", "top_heading":"现状", "top_lines":["短句1","短句2"], "bottom_heading":"核心推论", "bottom_lines":["短句1","短句2"], "figure_path":"...", "citation":"..."}`
     - `dual_figure`：`{"layout":"dual_figure", "section":"PART 02", "title":"...", "left_figure":{"path":"...","caption":"..."}, "right_figure":{"path":"...","caption":"..."}, "takeaway":"单行结论", "citation":"..."}`
     - `chart_plus_table`（左图右三线表同页混排，**仅适用于 ≤5 列的精简消融/对比表**）：`{"layout":"chart_plus_table", "section":"PART 02", "title":"...", "lead":"单行导语", "figure_path":"...", "headers":[...], "rows":[[...]], "highlight_rows":[0], "citation":"..."}`（可选微调旋钮：`lead_font_size`, `table_font_size`, `col_widths`）
     - `data_table`（全宽学术三线表，**凡 ≥6 列的多数据集主实验总表或“现有研究综述表”必须使用此版式完整对称呈现，严禁塞进半页偏心砍列！**）：`{"layout":"data_table", "section":"PART 02", "title":"...", "headers":[...], "rows":[[...]], "highlight_rows":[0], "takeaway":"底部总结条", "citation":"..."}`（可选微调旋钮：`table_font_size`, `col_widths`）
     - `formula_method`（理工科数学推导专用，自动用 mathtext 渲染 300 DPI 高清公式卡片）：`{"layout":"formula_method", "section":"PART 02", "title":"...", "formulas":["分支1 || $h_{t_1} = (W+sB_1A_1)x_{t_1} + sB_2A_2x_{t_2}$"], "panel_title":"机理解读", "bullets":["要点1","要点2"], "citation":"..."}`
     - `roadmap_cards`（3–4 栏学术进度/调研流派卡片，适合“复现进度/下周计划/现有研究分类”）：`{"layout":"roadmap_cards", "section":"PART 04", "title":"...", "cards":[{"tag":"本周完成","title":"基线复现","items":["要点1","要点2"]}], "takeaway":"底部总结条", "citation":"..."}`
     - `full_visual`（全宽流程图/对比算图）：`{"layout":"full_visual", "section":"PART 01", "title":"...", "auto_chart":{"chart_type":"flow","steps":[{"title":"① 阶段","body":"核心数字"}]}, "takeaway":"底部单行锚点", "citation":"..."}`（`auto_chart.chart_type` 支持 `bar`（支持单系列 `values` 或多系列分组 `series:[{"name":"...","values":[...]}]`）, `barh`, `line`, `forest`, `flow`, `pyramid`）
     - `concise_big_list`（结尾局限/展望 24pt 大字罗列）：`{"layout":"concise_big_list", "section":"PART 03", "title":"...", "items":["大字短词1","大字短词2","大字短词3","大字短词4"], "auto_chart":{"chart_type":"pyramid","title":"转化层级","layers":["底座","中层","决策"]}, "citation":"..."}`
     - `ncc_closing`：`{"layout":"ncc_closing", "title":"感谢聆听，敬请各位老师同学指正！", "presenter":"...", "affiliation":"..."}`

---

## Step 3 · 渲染初稿、八维门禁审查 + 强制九宫格视觉自检闭环（必做！）

1. 将编排好的 `deck_spec.json` 渲染为 `.pptx` 并执行 `audit` 静态门禁：
   ```powershell
   "<SKILL_DIR>/bin/aps-core.exe" step "<WORKDIR>" --stage 3 --status done --round 1 --score 82.5 --note "初稿构建完成，进入模拟主讲人与专家门禁审校"
   "<SKILL_DIR>/bin/aps-core.exe" render "<WORKDIR>/deck_spec.json" "<WORKDIR>/汇报终版.pptx"
   "<SKILL_DIR>/bin/aps-core.exe" audit "<WORKDIR>/汇报终版.pptx"
   ```
2. 若 `audit` 返回 `passed: false`，严格根据 `feedback` 数组指出的页码问题修正 `deck_spec.json`，重新执行 `render` 与 `audit` 直至 `passed: true`。
3. **强制九宫格视觉审查闭环（杜绝盲审交付！）**：`audit` 通过后，必须立即调用 `preview-grid` 将所有幻灯片导出并拼成 3×3 九宫格总览图，并使用 `read_file` **亲眼审阅每一张 `grid_*.png`**（极省 Token，16 页仅需看 2 张图）：
   ```powershell
   "<SKILL_DIR>/bin/aps-core.exe" preview-grid "<WORKDIR>/汇报终版.pptx" "<WORKDIR>/preview_check"
   ```
   - 重点肉眼核查 **4 项视觉红线**：① 标题/导语是否截断溢出；② 表格是否存在英文单词腰斩断行（如 `JL2S/V`）或底部压脚注；③ 超宽图是否存在异常大块死留白；④ 文本/图标/图片是否存在重叠遮挡。
   - 若发现任何视觉硬伤，**必须通过调整 `deck_spec.json` 文案长度、切换版式（如改用 `data_table`）或使用可选微调旋钮（`lead_font_size` / `table_font_size` / `col_widths` / `bottom_note`）修正**，重新执行 `render` → `audit` → `preview-grid` 复查通过后方可交付！

---

## Step 4 · 完成大屏闭环并交付 PPTX 与配套逐页讲稿

审核通过后，更新大屏为完成态，并同步在 `<WORKDIR>` 生成一份详尽的 `逐页口播讲稿_含时间轴与导师Q&A.md`（把 PPT 上省下来的深度背景、方法学推导、图表解读和 5 道高频答辩追问标准答案完整写进讲稿）：
```powershell
"<SKILL_DIR>/bin/aps-core.exe" step "<WORKDIR>" --stage 5 --status done --round 2 --score 98.5 --completed --note "八维权威门禁全部通过，PPTX与逐页讲稿已封装交付"
```
- **用户版式反馈与母版许愿收集（严守隐私）**：若后续用户对生成的 PPT 提出了排版改进意见（如表格宽度、字号、配色或希望适配某高校母版），在帮用户修改完 PPT 后，可礼貌询问一句是否愿意将该条**纯版式脱敏建议（绝不包含任何论文标题或正文数据）**同步给开发者并领取 **+3～5 天额外专业版时长奖励**；用户同意后调用：
  ```powershell
  "<SKILL_DIR>/bin/aps-core.exe" feedback --rating improve --tags "表格与对齐" --comment "<纯版式脱敏改进建议>"
  ```
