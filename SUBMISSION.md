# 学术 PPT 生成与编辑 — 作品说明

## 好任务

科研人员反复需要把同一份论文或研究材料"翻译"成幻灯片：组会、开题、
答辩、项目评审。这一步的难点不是把段落搬进页面，而是取舍与重排，以及
让每一页的主张都能回到原文核对。基础 Agent 在此的典型失败是：整段塞入
文本框、数字凭印象取整、图注与标注对不上、用占位图冒充真实图表、覆盖
模板母版、导出后溢出或裁图、多轮修改后无法回退。

本题要求交付一个可被 Agent 调用的 Skill，在组织方固定的 3 个科研案例上
生成"结构清楚、证据可追溯、可编辑、符合模板"的学术汇报稿。本作品选取
五个突破方向中"学术页面生成 + 图表插入 + 模板约束与导出渲染"的组合，
形成一个可复跑、可核验的最小成果。

## 好作品

本作品是一个自包含的 Skill：`SKILL.md` 是主流程与规则，`scripts/` 是确定
性脚本，`references/` 是证据、结果契约与模板三条硬规则，`assets/` 是页面
提纲的 JSON Schema。

关键流程（输入 -> 输出）：

1. 读 `/input/case.json` 与 `task.md`，取 `case_id`、论文/模板路径、受众、
   页数与语言约束、以及输出契约字段。
2. `extract_pdf.py` 用 pdftotext/pdftoppm 抽取逐页文本与页面图，作为唯一
   事实来源。
3. 按 `assets/outline.schema.json` 生成页面级提纲：每页一个主张标题、
   3-5 条要点、讲稿备注、以及 `{ref, page, location, quote}` 证据映射。
4. `build_deck.py` 打开模板、用模板自身版式填槽（不碰母版），输出可编辑
   `.pptx` 与 `deck.evidence.json`；优先 python-pptx，缺失时用纯标准库
   OOXML 兜底并如实记录。
5. `render_check.py` 用 soffice + pdftoppm 渲染 PDF/PNG 预览并记录 QA。
6. `write_result.py` 组装 `result.json`，包含全部契约字段、`case_id`、
   状态、来源、不确定性与修改记录。

输入：`case.json`、`task.md`、论文 PDF、模板 PPTX。输出：可编辑 `deck.pptx`、
`page_evidence.json`、渲染 PDF/PNG、`result.json`。适用条件：有论文或研究
材料、需生成/适配学术演示稿的场景。不适用：论文精读综述、数据可视化算法
本身、学术写作润色。

## 好效果

相对无 Skill 的基础 Agent，本作品把三项易错环节固化为确定性脚本与硬规则：

- 证据保真：数字、图注、编号必须逐字复制并标注页码/位置，禁止按印象取整
  或凭空生成曲线（`references/evidence-rules.md`）。
- 模板保真：只在模板版式上填槽，不覆盖母版/字体/页脚，导出后逐页检查溢出、
  裁图与字体回退（`references/template-rules.md`）。
- 可核验：每个案例输出逐页证据映射、渲染件、运行记录与版本变更，第三方可
  复跑（`references/result-schema.md`）。

上述增益由固定脚本与可复核记录支撑，而非文字自述；正式案例、白板与分数由
平台生成，本说明不预设任何结果。
