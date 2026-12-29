---
name: research-journal-club
description: "Prepare Chinese biomedical journal club talks from papers, full-text PDFs, source figures, tables and supplements. Use for 科研文献汇报、文献组会、论文做 PPT、逐图精读、补充图表解读、Discussion 专项、文献 PPT 修改、中文讲稿或导师答疑, including mechanism studies, immunology, TCRs, clinical trials and omics. Produce editable PowerPoint slides and native speaker notes when requested. Exclude routine progress reports and thesis defenses unless the user requests a literature presentation."
---

# 科研文献精读与汇报

按论文展开，用原图讲清作者做了什么、怎样比较、观察到什么。默认简体中文，基因、蛋白、模型、队列及专业缩写沿用原文。保留原始材料，另存新稿。

## 确定任务

- 只要求讨论、解读、方案、讲稿或评议时，完成相应部分就停。要求做 PPT 时，连续完成取材、制稿和复核。仅在无法确定论文或有影响结果的实质歧义时集中提问，优先给选择题。
- 默认单篇 20 分钟，约 18 分钟主讲，留 2 分钟交流。按论文和时长决定页数。深度精读可用 30–45 分钟。用户指定快速分享时，5–10 分钟聚焦关键发现及决定性对照，说明选讲范围。
- 多篇对读或 Discussion 专项覆盖全部指定文献。逐篇交代研究问题、回答和未解决的问题，再按争议比较。综述按原文章节及图表讲解，不虚构 Results。
- 修改旧稿时沿用已确认的模板、结构与术语，仅调整相关页及受影响的图号、讲稿、衔接和来源。用户明确指定的版式、页数、时长和修改范围优先。

## 默认的单篇原始研究结构

1. **题名与作者**。合并成一张纯文字题名页（`profiles`）。保留中英文题名、作者署名、期刊年份及第一作者和通讯作者简介。按期刊核对共同第一和共同通讯。结合机构履历简述单位、相关学术背景与研究方向，来源放备注。资料不足时只写经核实的身份与单位。略去分工、人物照片和封面配图。
2. **背景与设计**。紧扣引言，用 1 页（`rationale`）交代已知证据、关键矛盾、可能解释，落到具体可检验的问题。需要时分两页。随后单设 Study Design（`study`），优先用展示研究设计的原文图形摘要、流程图，缺少合适的图则根据正文绘制可编辑研究路线，标出对应图号。以最终机制为主的图留给讨论。
3. **结果**。依正文主图顺序，默认一幅完整主图一页。左上角用 Result 1 对应 Fig. 1，以此类推。标题用对应 Results 小标题的中文译文。跨小节或多图共用标题时按 [读图与证据核查](references/reading.md) 安排，保留主图编号。把关键补图、主表和扩展数据放回相应结果。
4. **讨论**。默认 1 页（`interpretation`）。左侧保留能解释发现的原文机制图或图形摘要，右侧按 1–4 编号。用具体小标题依次回答开场问题、解释机制或与既往研究的区别、说明研究意义、交代局限和未验证推断。无合适图片可排纯文字。只有多种机制或局限实质影响结论时才加第二页。主讲到此结束。
5. **备查**。按需补入有助于答疑的原图或表格。默认省去目录、纯过渡页、单独的创新点、重复总结、个人思考、课题启发和致谢页。讲稿也不作个人课题延伸。

## 从原文到交付

先读 [读图与证据核查](references/reading.md)。制稿时再读 [版式与验收](references/production.md) 和 [输入约定及示例](references/plan.md)。以下命令以 PowerShell 为例，先在技能目录执行 `$s = (Resolve-Path -LiteralPath .\scripts).Path`，随后进入技能外的本次任务目录。

1. 查齐正式论文、勘误、补充材料和可用源数据。按来源分别运行 `python "$s/paper.py" scan paper.pdf work/paper`，通读正文、方法和补件，回看原页。建立逐分图对照记录，标清已核对的材料、仅有正文转述的内容和缺口。
2. 运行 `python "$s/paper.py" crop paper.pdf work/figures work/crops.json --dpi 300`，不同来源分目录。逐图核对范围、图例、单位和对照。只取原文图，不用生成图补数据。
3. 逐页写 `work/plan.json`。主图用 `result`，补充证据页用 `support`，用 `points` 保存右栏的分图小标题与正文。保留图源、可编辑文字及原生中文讲稿。把读懂结果所需的实验对象、检测原理、对照目的、分析方法和关键数值直接写到相应分图旁。主结果页右栏正文通常 350–450 个非空白字符，按图调整，使用 10–10.5 磅。用备注补充读图顺序、次要参数、难点与答疑。
4. 运行 `python "$s/deck.py" work/plan.json work/talk.pptx`，随后运行 `python "$s/audit.py" work/talk.pptx --plan work/plan.json --out work/audit.json`。检查成稿与计划是否一致，另对照原文复核数据和结论，并逐页查看实际渲染。修正后重查。
5. 对重要或有争议的论文，尽可能让独立审阅者依据原文和成稿复核关键判断、补件、数字及图号。复杂版面另请他人复读。逐项解决分歧，保留未核实处的限定语。
6. 默认交一份中文名 PPTX。报告主讲与备查页数、预计时长、材料缺口及未验证的显示效果。清单、裁图、计划与检查结果留在工作目录，按需提供。

已有脚本可独立完成制作。可按需借用其他工具做原图溯源、术语统一、讲述节奏检查及原生模板修复。避免多套自动排版先后覆盖同一稿件。
