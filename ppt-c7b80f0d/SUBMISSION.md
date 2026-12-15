# SUBMISSION — Paper-to-Academic-PPT Skill (`paper-to-academic-ppt`)

## 1. 好任务（Problem & Motivation）

将学术论文转化为可直接登台汇报的 PPT，并不是把论文段落按顺序拆成多页文字，而是需要同时完成**叙事重构、证据保真、模板遵循、讲演分离与渲染复核**五项科研工程约束：
- 基础 Agent 在该任务中的典型失效包括：按论文原文顺序堆砌长段文字导致主线丢失；张冠李戴或引用不存在的 `Figure`/`Table` 编号；混淆方法示意图、前人基线与本文实验数据；新建空白幻灯片覆盖目标模板母版与页脚；备注缺失或逐字复读页内文字；以及长文本溢出边框或跨机缺字体崩版。
- 面向真实学术汇报场景，交付物必须是**可逐页编辑的 `.pptx` 源文件**、**每页可回溯到论文页码/章节/图表的证据映射表**，以及**经过渲染检查的 PDF/PNG 预览**。

## 2. 好作品（Skill Architecture, Usage & Applicability）

本作品交付一个独立可运行的 Agent Skill（入口 [SKILL.md](SKILL.md)，所有脚本位于 `scripts/`，规范与预设位于 `references/`），完整覆盖 4 类核心工作流：
1. **环境与真实输入探测**（`env_and_input_probe.py`、`extract_paper_assets.py`、`inspect_pptx_template.py`）：直接解析 `/input` 下的原论文 PDF（文本、页码、章节、表格、图注编号及高分辨率插图裁剪，含扫描件 OCR 回退）与真实 `.pptx` 模板/起始文稿（提取 Slide Master、全部 Slide Layout、占位符几何位置、主题色与字体）。
2. **页级主张与证据保真校验**（`validate_deck_spec.py`）：在生成 `.pptx` 前检查页数/时长节奏、单页信息密度、**备注与页内文字非重复度**、中英文论文 `Figure`/`图`/`Table`/`表` 编号存在性、**页内数值原文核对与防夸大措辞检查**以及证据类型区分（`experimental_data` / `schematic` / `prior_work` / `limitation`，防止把示意图当实验数据），致命错误阻断、风格提示非阻塞。
3. **模板占位符保真生成与原地编修**（`build_deck.py`、`edit_pptx.py`）：直接加载真实模板 `.pptx` 并**真正复用模板原生标题/正文/双栏占位符**（继承 `a:clrScheme` + `a:fontScheme`、自动映射跨平台度量兼容开源字体、按列宽与框高动态适配字号防窄框溢出、钳位防撞页脚、支持多图并列与保留高亮行的大表格），同步输出 `slide_evidence_map.json`；针对已有文稿的修改需求，支持 10 种保源原地操作（含 `insert_slide`、`add_image`、`GroupShape` 与表格保格式替换）并记录 `change_log.json`。
4. **渲染与 13 项跨格式质量审计**（`render_and_audit_pptx.py`、`build_result_json.py`）：调用 LibreOffice（`soffice --headless`）与 `pymupdf`/`pdftoppm` 导出真实 PDF 与逐页 PNG，自动执行 13 项检查（含 `GroupShape` 递归、**PPTX↔PDF 跨格式文本召回一致性**、母版与 `evidence_type` 标注核查、字号/越界/遮挡/畸变检测），最终汇总为符合 `output_contract` 的 `result.json`。

- **适用条件**：论文 PDF/Markdown/数据表转学术报告 PPT、套用机构/会议 `.pptx` 母版模板、以及对现有学术 PPT 做保源编修与渲染复核。
- **能力边界**：本 Skill 不负责替代研究者开展原始统计学重算、新科研插图从零美化或论文正文润色，只对输入论文事实到可讲解、可核验、可编辑学术 PPT 的无损转化负责。

## 3. 好效果（Verification & Comparative Evidence）

- **公平对照原则**：正式 3 案例 × 3 次重复的 Baseline Agent vs. Skill Agent 评分由平台 Harbor 评测环境统一运行产出，本提交不包含预制答案或编造的基准分数。
- **结构化质量与效率增益机制**：相比无工具基础 Agent，本 Skill 通过确定性模板占位符真正复用与跨平台度量兼容字体映射（杜绝破坏母版与导 PDF 换行崩版）、真实 PDF 图注索引与按框宽高防溢出排版、中英文数值/图号/夸大表述保真核对、备注去重校验以及 13 项跨格式 PPTX↔PDF 审计，显著提高科学准确度与一次成型质量。
- **本地自动化自测验证**：内置 `tests/run_self_test.py` 在临时沙箱中动态构造真实多版式 `.pptx` 模板与合成论文素材，完整验证包体约束、模板解析、页级校验（含假图号与复读备注预警）、保母版 `.pptx` 生成、原生表格与插图零畸变嵌入、原地编辑、渲染审计及 `result.json` 契约校验全部通过。
