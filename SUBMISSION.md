# SUBMISSION — 论文转学术 PPT (`ppt-c7b80f0d`)

## 1. 好任务（What Problem & Why It Matters）

在学术报告、组会汇报、学位答辩和学术会议场景中，研究者经常需要将一篇结构冗长、按“引言—相关工作—方法—实验—讨论”平铺的论文，转化为受限于固定时长、页数和机构模板的可讲述演示稿。

通用大模型或基础 Agent 直接执行“论文转 PPT”时，普遍存在六类高发失败：
1. **主线断裂与段落粘贴**：机械照搬论文章节标题并堆砌大段正文，导致页面信息过载、口头讲述逻辑不连贯；
2. **科学事实失真与归属混淆**：遗漏数值单位/误差范围/样本量与适用条件，混淆“本文结果”与“前人基线”，或将概念示意图误作实证数据展示；
3. **图表引用错位与提取失控**：引用论文中不存在的图号、图表拉伸变形，或在矢量图/扫描件/加密 PDF 场景下直接失败或编造内容；
4. **破坏母版与换机崩版**：忽略输入模板从零新建空白页、覆盖页脚/页码占位符、压缩字号至不可读，或因 Linux/Windows 缺字体导致 PDF 导出乱码/错位；
5. **讲者备注形同虚设**：缺失备注或仅复制页面要点，缺乏过渡衔接、视觉引导与答辩追问依据；
6. **交付不可核验**：缺少逐页来源索引、真实 PDF/PNG 渲染检查与 `output_contract` 契约校验。

本任务聚焦**论文内容到可讲页面的结构化转化、逐页证据绑定、模板受控编译与可核验交付链路**，解决科研汇报从“手工逐页排版改稿”到“可复现、可编辑、可溯源交付”的核心痛点。

---

## 2. 好作品（How the Skill Works & Key Capabilities）

本作品交付一套可直接被 Harbor / Agent 加载的模块化 Skill（`paper-to-academic-ppt`），采用**“证据账本 + 模板取证 + 确定性编译 + 七项自动质检”**的六阶段流水线，全部提交文件为纯 UTF-8 文本与 Python 脚本（无任何二进制成品）：

### 核心架构与模块
1. **契约优先初始化与保全打包 (`scripts/pack_result.py`)**
   - Phase 0 即以 `--bootstrap` 模式原子写入保留原始 `output_contract` 全字段与 `case_id` 的 `result.json`（诚实标记 `partial`），防止超时或中途异常导致契约残缺；终态打包时自动汇聚 `.pptx`、`.pdf`、预览图、`evidence_map.json`、`evidence_matrix.csv`、`evidence_verify_report.json` 与审计结果。
2. **多格式论文解析与证据账本 (`scripts/paper_ingest.py`)**
   - 支持 PDF / Markdown / LaTeX / DOCX / TXT，记录源文件 `sha256` 与字节数，抽取逐页文本、章节结构、图/表/公式索引（中英双语正则）、带单位与不确定度的数值句索引，以及嵌入式高分辨率栅格图和 PDF 归一化区域裁剪（`crop` 子命令，适配矢量图与图片公式）。
   - 透明处理**加密 PDF、低文本扫描件、图片公式、缺失图表**等异常，不崩溃、不编造。
3. **独立原文引文与页码核验 (`scripts/verify_evidence.py`)**
   - 在编译 PPT 之前，独立核查每页 `evidence[]` 的引文 `verbatim`（支持 NFKC 与跨行连字符归一化）是否真实存在于所引用 `page`（PDF 走 PyMuPDF 双序提取，文本论文走 `paper_text.json`）；若页码错位自动全书检索 `alternative_pages`，并校验源文件 SHA-256 完整性。
4. **模板与起始稿取证 (`scripts/template_inspector.py`)**
   - 自动解析 `.pptx`/`.potx` 的幻灯片尺寸、母版主题色/字体方案、所有版式与占位符几何位置、起始稿已有页面，以及通过 `fc-list` 审计宿主机可用字体并推荐中英文安全回退字体。
5. **模板受控的可编辑 PPTX 编译器 (`scripts/build_deck.py`)**
   - 直接打开输入模板（保留母版、版式、主题色与页脚），优先绑定模板原生正文/双栏占位符（并在 `build_report.json` 记录 `placeholder_binding`），仅在占位符不足时采用安全区切分；支持在 `slide_plan.json` 中内联 `pdf_region` 自动高 DPI 裁剪矢量图/子图，同步导出 `evidence_map.json` 与评审友好的 `evidence_matrix.csv`。
   - 强制字号下限（标题 ≥ 20pt、正文 ≥ 14pt、表格 ≥ 11pt、来源标注 ≥ 9.5pt）、等比例锁图防变形、原生可编辑表格与五段式独立讲者备注。
6. **真实渲染与七项自动化质检门控 (`scripts/audit_and_render.py`)**
   - 调用 LibreOffice 渲染真实 `.pdf`，调用 PyMuPDF / `pdftoppm` 渲染逐页 `.png` 与总览拼图 `preview_grid.png`（若环境缺少 LibreOffice 则如实标记 `libreoffice_unavailable`，绝不伪造）。
   - 自动执行 7 项门控：页数/时长预算、模板完整性、越界与形状重叠检测、字号/密度/泛化标题检测、数值与证据回溯核对、讲者备注完整性与防复述（Jaccard 相似度）检测、字体与渲染安全检查。

### 输入、输出与适用条件
- **输入**：`/input/case.json`、`task.md`、论文原文（PDF/MD/TEX/DOCX/TXT）、可选模板或起始演示稿（`.pptx`/`.potx`）。
- **运行期输出**（位于 `/app/output/`）：原生可编辑 `.pptx`、真实渲染 `.pdf` 与逐页 `.png` 预览、`evidence_map.json`、`audit_report.json`、`build_report.json`、`result.json`。
- **依赖**：Python 3.9+、`python-pptx`、`Pillow`、`pymupdf`（或 `pypdf` 回退）；PDF/PNG 预览依赖 `soffice`（LibreOffice）与 `pymupdf`/`pdftoppm`。

---

## 3. 好效果（Verification Evidence & Honest Boundaries）

### 本地端到端自测与能力验证（非平台正式评测结果）
- **自动化集成测试 (`tests/test_pipeline.py`)**：在隔离临时目录中构造合成学术论文（含 Markdown 与 PDF 双路径）、自定义机构母版模板 `.pptx`（含页脚/页码占位符与示例页）以及异常场景（缺图回退、超页数检测、泛化标题检测、备注复述检测、契约字段保留验证），验证全链路 `paper_ingest -> template_inspector -> build_deck -> audit_and_render -> pack_result` 稳定通过，生成的 `.pptx` 可被 `python-pptx` 完整回读且无母版破坏、无越界/重叠、全部 `output_contract` 字段完整保留。
- **相对基础 Agent 的预期增益机制**：
  - **质量增益**：通过模板取证 + 安全区几何布局 + 七项自动审计（含数值回溯与备注 Jaccard 防复述），系统性消除常见崩版、字号过小、归属混淆和备注抄页面问题。
  - **效率增益**：将繁琐易错的手工 `python-pptx` 坐标编写封装为可复用确定性编译器，Agent 只需聚焦科学主线与 `slide_plan.json` 证据编排，单次构建与审计仅需数秒，在 64 步预算内即可完成 v1 构建 + 审计 + v2 精修。
  - **可核验性**：每页自动生成 `evidence_map.json` 溯源记录和底部来源/性质标签，并留存 `build_report.json` 与 `audit_report.json`。

### 诚实声明（未包含正式平台成绩）
- 截至本次提交包编写时，**尚未获得平台在 3 个固定隐藏案例 × 3 次重复条件下的正式对照评分结果**；本文件不编造任何正式评测得分、白板对照百分比或隐藏案例表现，实际增益以平台 Harbor 评测器在相同输入、模板和预算下的实测结果为准。
- 本地开发机若未安装 LibreOffice，本地测试会对渲染器缺失分支（`libreoffice_unavailable`）与完整审计逻辑分别进行真实测试；在包含 LibreOffice 的 Harbor 容器内将自动执行真实 PDF 与逐页 PNG 渲染。
