# 提交说明：SlideLedger 模板套用与格式适配 Skill

## 好任务

这道题的真实痛点是：**"这份 PPT 看起来像用了模板"和"模板真的被套用了"是两件
事，而后者平时无法验证。** 科研人员在把论文材料迁到指定模板时，反复遇到同一组
问题：论文原文被整段粘进默认主题，母版和版式其实没有继承；文本框溢出后靠把字号
压到不可读来硬塞；图表图片被拉伸出变形、坐标轴被裁掉；只改好封面和前三页；导出
PDF 后字体被替换、文本框丢失、图注错位；改了几轮之后说不清哪一版是交付版。

这些问题的共同结构是：**错误在产物上几乎看不出来，但要复核时又没有证据。** 所以
本作品不把"我用了模板""引文都对得上""导出没问题"当作可以自述的结论，而是把每条
结论都变成一个**会在出错时失败的命令**——这是它对普通 python-pptx 脚本的实质
区别。

## 好作品

### 入口与命令

`SKILL.md` 是 Skill 入口，name 为 `slide-ledger-template-conformance`。
评测时一条命令跑完整链：

```bash
python sliderun.py --input /input --work /app/work --out /app/output
```

它逐步执行 `paper_extract → inspect_template → draft_plan → build → render →
conformance → consistency → audit → publish`，每步成败写进 `run_report.json`；
某步失败会点名该步，并仍然发布已有产物，**不会**把失败步骤报成成功。

需要逐步控制时，`pptforge.py` 提供 15 个子命令：`discover`、`paper`、
`inspect-deck`、`draft`、`plan-check`、`build`、`render`、`conformance`、
`parity`、`consistency`、`package`、`audit`、`publish`、`diff`、`history`、
`fonts`、`contract`。

### 关键机制（与普通脚本的差别）

1. **证据由构造保证，不靠事后碰运气。** `pptlib/draft.py` 从论文分页文本里挑选
   **原文整句**作为每条 claim 的 `quote`，并绑定真实页码与章节。这样逐字引文核对
   和数字回源在生成时就已经成立。改写的标题会标 `authoring:
   summary_of_source_sentence`，不冒充引文。缺失的章节被写进 `draft_report.json`
   的 `gaps`，**不编造**。

2. **模板套用有指纹。** `pptlib/conformance.py` 对模板的 theme / slideMaster /
   slideLayout / presProps / tableStyles 逐部件求 SHA-256，输出件必须逐部件一致
   才算 `template_adopted: true`。这里有个必须处理的细节：python-pptx 保存时会自
   带一个 notesMaster 主题部件，所以整份部件集合本来就会不同——检查比较的是
   **模板自己的部件**，否则这个检查永远不会失败。

3. **继承关系可查。** 逐页读出实际绑定的 layout 部件名，以及页面上每个占位符的
   `idx`；`idx` 不在该 layout 声明集合内即为 orphan 占位符，直接判失败。这能抓
   到"从别的版式粘过来"这种看起来正常、实际不继承任何位置/字号的情况。

4. **导出与源文件双向对齐。** `export_parity.json` 同时比较：页数=张数、页面宽高
   比与幻灯片宽高比之差 < 0.01，以及**幻灯片词集与 PDF 词集的双向差集**。用 4 字
   以上词的集合而不是子串匹配，是为了对换行和连字符不敏感、又仍能抓到丢失的文本
   框和过期导出。PDF 读取用自带的 `pptlib/pdftext.py`（纯标准库，解析对象流、
   页面树、`Tj/TJ`、`/ToUnicode` CMap），所以在没装 PyMuPDF/pypdf/poppler 的机器
   上行为一致；完全读不出时判 `pdf_unreadable` 且 **不通过**。

5. **图表等比、版式跨页一致、整册完整性。** `pptlib/batch.py`：图片按内在像素比
   等比 letterbox（`ASPECT_TOL=1.5%`，有裁切即报告）；页脚/标题/边距的带状统计
   **在同一 layout 内比较**（`BAND_TOL_PT=1.5`），因为模板本来就允许封面与内容页
   不同；zRelationships 逐个解析，坏链点名具体 `.rels` 与目标。

6. **检查本身被检查过。** `validators/positive_controls.py` 先构建正确的稿子，再
   注入本题点名的每一类缺陷——拉伸的图、未渲染的文本、orphan 占位符、断裂的关系、
   被截断的 PDF——然后断言对应检查**确实失败**。本地 7/7 全部按预期翻转
   （`validation_report.json`）。一个从没失败过的检查等于没被测试过；开发过程中
   这个原则抓到了一个真实缺陷：`slide.shapes.title` 每次访问返回新代理对象，
   `shape is title` 永远不成立，导致版面一致性检查实际上什么都没测就报"一致"。
   已改为按 `shape_id` 比较，并由 `tests/test_conformance.py` 锁定。

7. **契约按平台下发动态生成，不写死。** 平台在 `/input/case.json` 下发
   `output_contract`，形状不定（`{"required_fields": [...]}`、`{"fields": [...]}`、
   JSON-Schema `{"properties": {...}}` 或平铺 map 都会出现）。`publish` 会收集契约里
   声明的**每一个**字段名——包括本包从没特判过的名字——用真实数据填；对本包没有
   专门映射的字段名，填一个明确标注 `filled_by: dynamic_contract_fill` 的产物指针，
   而不是编造值。用适配器注入平台才会给的 `provenance`、`novel_custom_field` 字段
   实测，结果全部被覆盖、`status: success`。

8. **产物可字节复现。** deck 的 zip mtime、core-property 日期，以及导出 PDF 的
   `/CreationDate`、`/ModDate`、`/ID`、XMP 时间戳都固定，所以同一 plan + 同一输入
   产出**字节一致**的 `deck.pptx` 与 `deck.pdf`。这不是"宣称稳定"，而是可以被复核者
   用 sha256 直接验证的重跑一致性（`R7` 项实测通过）。

### 适用条件

适合：论文 PDF/DOCX/TXT/MD + 指定 `.pptx`/`.potx` 模板或起始稿 → 可编辑 pptx +
导出 PDF/PNG + 逐页证据。支持原生表格、原生图表（柱/条/堆叠/折线/饼/环/面积/
散点）、PNG/JPEG 图、PDF 页裁取、讲稿、逐页 claim/quote/页码映射、局部编辑
（keep/edit/new/move/delete/replace）、版本 diff、`output_contract` 动态映射。

不负责：动画、宏、嵌入字体、公式对象、任意形状几何编辑、自动 OCR、翻译、新的统计
分析。字体缺失、渲染失败、抽取失败都会显式记录，不会静默降级。

## 好效果

### 真实运行的本地验证（不是平台得分）

环境：Windows 11，Python 3.12.14，python-pptx 1.0.2，Pillow 12.3.0，lxml；渲染用
PowerPoint COM（本机无 LibreOffice）。

- **端到端**：`sliderun.py` 在合成案例上 9/9 步全部 `ok`，`audit` 31/31 项通过，
  0 error / 0 warning；产出 `deck.pptx` + `deck.pdf`（5 页）+ 5 张逐页 PNG +
  contact sheet + `result.json`/`contract_check.json`/`output_manifest.json` +
  输入快照 + 版本记录。
- **真实草拟计划**：`draft.py` 从 `paper.md` 自动切出 abstract/methods/results/
  limitations/conclusion，生成 5 页，`claims` 全部是原文整句，`evidence`
  5/5 全部 `mapped`（不是 partial）。
- **模板套用与继承**：`conformance` 在输出件上报 `template_adopted: true`、
  `inheritance_intact: true`、5/5 页都在模板已知 layout 上；`export_parity`
  报 `export_matches: true`、`text_lost: 0`、`text_extra: 0`。
- **编辑模式**：在 `starter.pptx` 上做 keep/edit/insert 的 5 页改稿，
  `base_theme_preserved: true`，`conformance` 通过，渲染 5 页、对齐一致。
- **正向/负向对照**：`validators/positive_controls.py` 7/7 控制项按预期
  （1 项"正确稿必须全过"，6 项"注入缺陷必须被抓"）。
- **真实感 DOCX 压测**（`tests/stress_docx_case.py`）：6 章节 DOCX + 图 + 表 +
  6 页预算 → 6/6 证据 mapped、模板套用、继承完好、audit 32/32 零错误零警告。
  这个压测暴露并修掉了两个只在真实材料出现的缺陷：DOCX 表格被当成"一句长文本"
  混进结论页、图注（`Figure 1.` 换行后）被当成正文 bullet；已加表格/图注剥离，
  bullet 也按从句边界收紧到 ≤16 词，完整原句仍留在 evidence 的 quote 里。
- **可复现性**：同一输入两次运行，`deck.pptx` 与 `deck.pdf` 的 sha256 **完全相同**。
- **官方 local-eval 闸门**：用题目配套的 `local-eval-skill`（依据官方评分表 + Harbor
  约定，仅标准库离线）对本包实测：**0 FAIL，本地可测分 56/56 满**（另需 15 分渲染项在
  有 LibreOffice 的 Harbor 镜像侧体现；`GITHUB_URL.txt` 已补，+5 附加分可达）。
- **单元测试**：`python -m unittest discover -s tests` → **34/34 通过**，覆盖
  草稿引文真实性、页数预算、orphan 占位符、页数不符、拉伸检测、`fit_box` 等比、
  坏关系、版面漂移、以及自带 PDF 解析器读取真实导出文本。

以上都是合成/本地验证，**不是平台三个固定案例的结果，也不是平台分数**。正式的
三个案例由平台用同一官方 DeepSeek Harness 运行，对照白板由组织方提供。

### 与基础 Agent 的差异（有可复算的 benchmark）

基础 Agent 的典型产物是一段一次性 python-pptx 脚本：模板被当样式参考、字号靠
`fit_text` 或肉眼、图片 `add_picture(w=..., h=...)` 直接给两个尺寸（即拉伸）、
导出后不比对。本作品把**模板部件指纹、占位符继承、双向文本 parity、图片内在比例、
同版式带状几何、关系完整性**都做成可重跑的 JSON 证据，并且用正向对照证明这些
检查会对相应缺陷失败。

**可复算对照证据**：`benchmarks/run_benchmark.py` 在**相同三篇输入、同一模板**上，
让"朴素一次性脚本"（基础 Agent 代理）与本 Skill 各产出 deck，再用**同一套客观检查**
打分（模板套用、图片比例、版面几何、逐页证据、数字回源、自查清零）。结果见
`benchmarks/benchmark_results.json` / `BENCHMARK.md`：

| 指标 | 朴素脚本 | 本 Skill |
|---|---|---|
| 8 项客观检查通过率（3 例均值） | 0.458 | **1.0** |
| 保持给定模板的案例数 | 0/3 | **3/3** |
| 拉伸变形的图（合计） | 1 | **0** |
| 逐页证据覆盖率（均值） | 0.0 | **1.0** |

必须说清边界：这里的"基础 Agent"是**脚本化的下边界代理，不是真实大模型跑分**，
所以差值代表"结构上保住了什么"，不等于模型对模型的效果量。真实分数由隐藏 verifier
对实际效果与增益的评价决定；本提交不宣称已取得平台分数。

### 已知限制

- 官方 3 个固定案例数据未能取得（WenYon 数据集需要 Bohrium 会话；本次只有
  Playground token），因此**没有跑过官方案例**，所有效果数据来自合成案例与
  本机真实渲染。
- benchmark 里的"基础 Agent"是脚本化的下边界代理，不是真实大模型跑分；差值代表
  结构保证，不是模型对模型的效果量。
- 本机只实测 PowerPoint COM 渲染；LibreOffice 分支与 `pdftoppm` 分支未在本机执行
  （代码存在，失败会在 `render_manifest.json` 记录并降级为 partial）。官方
  local-eval 的 R8 渲染项需在有 LibreOffice 的 Harbor 镜像侧体现。
- 页面 geometry 是**按版式分组的带状一致性**，不是逐像素视觉 diff；它抓位移和
  越界，不判断审美。
- 文本自适应是启发式行数估算 + 3% 阶梯降级；极端字体替换下仍需看渲染页确认。
- 逐页证据核对是字符串/数字级验证（引文定位、数字整 token 回源），**不**证明
  统计口径、单位、分母或图表语义正确；这仍需人工判断，已在 `limitations` 标注。
- PDF 自带解析器不处理 LZW/ASCII85 编码与加密 PDF；遇到时会显式报告而非静默空页。