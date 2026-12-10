# Illustrative Minimal Example (示例说明)

> **IMPORTANT / 重要声明**：本目录中的所有文件均为**最小可复现示例（Illustrative Demo）**，用于展示本 Skill 的输入格式、调用命令与输出结构，**并非平台正式评测案例，也不是正式测评结果**。正式评测时，Agent 必须读取容器内 `/input/case.json`、`task.md` 及真实论文与模板文件。

## Files in This Directory

- `sample_paper.md`: 一篇合成的微型学术论文示例（含示意图 Fig. 1、实验结果 Fig. 2、对比表 Table 1、公式 Eq. (1)、单位与局限性）。
- `sample_case.json`: 模拟的 `case.json`（含 `case_id`、听众/时长/页数约束及 `output_contract`）。
- `sample_slide_plan.json`: 由论文重组生成的证据绑定版 `slide_plan.json`（展示主张式标题、逐页证据来源、本文/他人结果区分、示意图/实验数据区分，以及五段式讲者备注）。
- `sample_result.json`: 保留 `output_contract` 全字段的示意输出结构（仅作格式参考）。

## Minimal Invocation Walkthrough (最小调用命令)

假设当前目录为本 Skill 根目录，输出目录设为临时目录 `/tmp/demo_out`（勿将生成的二进制文件放回提交包）：

```bash
# 1. 解析论文并生成证据索引
python scripts/paper_ingest.py --input examples/sample_paper.md --out-dir /tmp/demo_work/ingest

# 2. （若有模板）检测模板母版、占位符与字体
# python scripts/template_inspector.py --template /path/to/template.pptx --out /tmp/demo_work/template_profile.json

# 3. 基于 slide_plan.json 编译可编辑 PPTX 与逐页证据映射
python scripts/build_deck.py \
  --plan examples/sample_slide_plan.json \
  --out /tmp/demo_out/demo_deck.pptx \
  --evidence-map-out /tmp/demo_out/evidence_map.json \
  --build-report-out /tmp/demo_out/build_report.json

# 4. 真实渲染 PDF/PNG 预览并运行 7 项自动化质量门控
python scripts/audit_and_render.py \
  --pptx /tmp/demo_out/demo_deck.pptx \
  --out-dir /tmp/demo_out \
  --paper-text /tmp/demo_work/ingest/paper_text.json \
  --evidence-map /tmp/demo_out/evidence_map.json \
  --page-limit 6 \
  --duration-min 5

# 5. 组装保留原始 output_contract 的 result.json
python scripts/pack_result.py \
  --case-json examples/sample_case.json \
  --out /tmp/demo_out/result.json \
  --pptx /tmp/demo_out/demo_deck.pptx \
  --evidence-map /tmp/demo_out/evidence_map.json \
  --audit-report /tmp/demo_out/audit_report.json \
  --build-report /tmp/demo_out/build_report.json
```
