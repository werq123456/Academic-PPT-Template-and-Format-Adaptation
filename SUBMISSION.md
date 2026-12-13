# 学术 PPT 模板与格式适配（`academic-ppt-template-forge`）作品说明

## 好任务

科研人员在会议口头报告、学位答辩与基金评审场景中，常需将论文内容套入单位/会议给定的官方 `.pptx`/`.potx` 模板，或将已有的旧版 4:3 / 旧母版演示文稿整册迁移到新母版。现有 Agent 或工具在此类任务中的典型失误包括：

1. **假套模板**：仅把文字粘贴在空白页上，并未真正继承目标模板的母版、版式、主题字体、主题色与页脚；
2. **只改前几页**：封面和前 2–3 页套了新模板，后半册仍残留旧母版或标题上下错位；
3. **跨比例变形与内容丢失**：4:3 迁至 16:9 时图表被拉伸变形，或重绘后丢失原生可编辑图表、表格与讲者备注；
4. **字体缺失与导出不一致**：容器缺少模板字体时静默替换导致溢出崩版，且未提供真实渲染的 PDF/PNG 复核凭证。

本 Skill 将**模板盘点、原生母版图迁移、逐页占位符绑定、整册批量一致性核验与真实 Office 渲染复核**串联为可独立复跑的确定性流水线。

---

## 好作品

`academic-ppt-template-forge` 为纯文本封装的 Agent Skill（含 `SKILL.md`、4 份参考规范、6 个模块化脚本及离线合成示例），覆盖「按模板新建」「跨母版/跨比例整册迁移」「局部保真改稿」三类场景：

1. **全量输入与模板字体盘点（`scripts/paper_intake.py`）**：计算 `/input` 全文件 SHA-256 指纹，提取 PDF 分页文本、`Figure/Table` 图注锚点、内嵌原图并支持精确区域裁剪（`crop`），同时解析所有 `.pptx`/`.potx` 的画布尺寸、母版/版式/占位符 `idx` 与主题字体，与环境可用字体（`fc-list`）对照。
2. **模板保真新建与改稿引擎（`scripts/build_deck.py`）**：
   - `mode: "new"` 直接加载 `.pptx`/`.potx` 真实母版并清除示例页，保存后对全部 `slideMasters`/`slideLayouts`/`theme` XML 做规范化 C14N SHA-256 无损校验；
   - `mode: "edit"` 支持 `keep_slides` 缩页重排、跨 Run 精准文本替换及未改页 XML 字节级一致性验证；
   - 原生支持 5 类色盲友好图表、出版级表格、等比例图片 + 图注、加粗引导短语、页底溯源条及互补型讲者备注与独立 `speaker_notes.md`。
3. **原生 OOXML 跨母版/跨比例迁移引擎（`scripts/adapt_template.py`）**：
   - 将目标 `.pptx`/`.potx` 的母版、版式、主题及内部媒体关系完整导入现有 `.pptx` 包中，重绑每页 `slideLayout` 关系与占位符标记，`inherit_text: true` 自动剥离旧硬编码字体/颜色覆盖使目标主题生效；
   - 支持 `scope: "all"` 整册迁移与 `resize_to_template: true`（4:3 → 16:9 等比适配），完整保留原生图表、表格、图片与讲者备注，且兼容母版继承占位符几何。
4. **原生 Office 渲染与整册批量一致性审计（`scripts/render_and_audit.py`）**：
   - 级联 LibreOffice Impress 与 Microsoft PowerPoint COM 导出真实 PDF、逐页 PNG 与总览 `contact_sheet.png`；
   - 除画布对齐、空白检测与形状重叠检测外，专门输出 `batch_consistency`（整册单母版覆盖率 `single_master_coverage_pct`、跨页标题垂直位置极差 `content_title_top_spread_in`、模板主题字体 vs 导出 PDF 字体对照及备注覆盖率）。
5. **动态合同组装（`scripts/build_result.py`）**：读取 `/input/case.json` 组装并校验 `/app/output/result.json`。

**适用条件**：适用于基于真实 PPTX/POTX 模板新建、整册模板/画布迁移及局部格式改稿；依赖 Python 3.9+（`python-pptx`、`PyMuPDF`、`Pillow`、`lxml`）与 LibreOffice / PowerPoint。

---

## 好效果

在完全虚构的离线合成验证套件（`scripts/self_test.py`，不含官方隐藏案例）上，全部 7 项核心能力与对抗校验均获 `PASS`：

- **模板新建（`.potx` → 4 页 16:9）**：校验 `25` 个母版/版式/主题 XML 部件 100% 无损，PowerPoint 16.0 实导出 4 页 PDF、逐页 PNG 与 `contact_sheet.png`，`verdict: PASS`，单母版覆盖率 **`100.0%`**，跨页标题垂直偏差 **`0.0 in`**，零形状重叠；
- **跨比例整册迁移（4:3 旧母版 3 页含图表/备注 → 16:9 新 `.potx` 目标母版）**：`adapt_template.py` 一次性整册迁移 3/3 页至新母版，画布由 `10.0 × 7.5 in` 精准适配为 `13.333 × 7.5 in`，原生图表、正文文本与讲者备注 100% 保留，PowerPoint 渲染与批量一致性检查全部 **`PASS`**（`single_master_coverage_pct: 100.0%`）；
- **保真改稿与对抗拦截**：验证 `keep_slides` 缩页 + 跨 Run 文本替换 + 未改页 XML 字节无损，3/3 约束违例（超时、超页、未知证据）确定性拦截，Harbor 文本提交包规范全过。

*注：以上为离线合成验证结果；正式 3 个固定案例与基础 Agent 的官方公平对照分由平台评测系统运行生成。*
