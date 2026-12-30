# 科研文献精读与汇报

把生物医学论文、原图和补充材料整理成中文组会汇报。按论文 Results 的顺序讲图，保留关键对照、方法和定量结果，逐页附中文讲稿。适用于实验研究、临床试验、免疫学和组学论文。

[下载技能 ZIP](https://github.com/anvajhhf/research-journal-club/raw/refs/heads/main/research-journal-club.zip) · [下载 Windows 安装程序](https://github.com/anvajhhf/research-journal-club/raw/refs/heads/main/Install-JournalClub.cmd) · [查看技能文件](skills/research-journal-club/)

## v5 独立阅读版

默认让有专业基础、没读过论文的听众关掉备注也能理解主线。每组实验讲清研究目的、样本与对照、检测方法、定量结果和结论范围。没有指定时长时，详细版主讲约 20–22 分钟，按论文难度调整页数。

- 背景与科学问题先试排一页。多项先例可以放在一起讲，长短段落按需分配空间。若需展开前期原图、独立研究问题或内容过密，再分开讲。
- 普通主图保留一页。分图过密时按问题拆为同号续页，关键补图随主图，整图留作备查。
- 临床试验分开讲设计假设、实际结果、事后校正和应答者分析。免疫学实验说明阳性判据、各组分母、峰值来源及功能证据的限度。
- 材料从患者换到动物、读数从细胞比例换到绝对数时，正文交代每次比较的对象、分母和限制。影响主结论的补图随结果讲解。
- 全稿的可编辑文字用黑色，表头用浅灰底，论文原图保留原色。来源、图表许可和讲稿放在原生备注，取消页面底部的出处、版权和页码。
- 通过 `on_slide` 指定必须在正文出现的完整句子。成稿检查会区分只见于备注和完全遗漏的句子。图表读数可用 `must_show` 标记。核对后还要隐藏备注通读，逐页确认结论和证据相符。

## 怎么用

提供论文 PDF、补充材料和汇报时长。例如，可以提出这样的要求。

> 请把这篇论文做成 20 分钟的中文组会 PPT。按原文顺序逐图讲结果，说明各组用了什么方法、怎么比较、得到了什么结果。遇到复杂主图时按实验问题分成同号续页，把决定结论的补图放到对应结果附近，其他补图放在附录。每页写好中文讲稿。

也可以只要求解读一张图、复核统计口径、修改已有 PPT，或准备组会答疑。

## 安装

- **ChatGPT** 在「插件 → 技能 → 添加 → 从电脑上传」选择上面的技能 ZIP。请使用单独的技能压缩包，GitHub 的 Code 菜单下载的是整个项目。具体入口和审核结果以账号为准。见 [官方说明](https://help.openai.com/en/articles/20001066-skills-in-chatgpt)。
- **Windows 上的 Codex** 将上面两个下载文件放在同一目录，保留文件名。检查安装程序内容后双击运行。程序先校验压缩包，再把 12 个文件装到当前用户的 `%USERPROFILE%\.agents\skills\research-journal-club`。也可在该目录打开命令提示符，运行 `Install-JournalClub.cmd /check` 只做预检。
- **其他本地环境** 将 ZIP 中的 `research-journal-club` 文件夹解压到 `~/.agents/skills/`。见 [Codex 技能目录说明](https://developers.openai.com/codex/skills/)。

本机安装和 ChatGPT 账号导入分别管理。安装程序离线运行，更新时请同时下载新版 ZIP 和同版 CMD。程序逐文件校验后，可将完整未改动的 v4 自动备份到技能目录之外，再安装 v5。已安装同一版时只做核验。检测到本地修改、额外文件或不匹配的版本时会停止，保留原目录。

## 汇报结构

| 部分 | 重点 |
| --- | --- |
| 题目与作者 | 中英文题名、期刊、年份、作者和必要的学术背景放在同一页 |
| 研究背景 | 从引言梳理已知发现、尚未解释的现象和本文提出的问题 |
| 研究设计 | 优先采用展示实验设计的原文图，必要时按全文绘制可编辑流程图 |
| 结果 | 默认一项结果对应一张主图，用原文小标题的中文译文，右侧按分图解释对象、技术、对照和读数 |
| 讨论 | 按需分点，通常用四点概括主要发现、与既往研究的关系、意义及局限 |
| 附录 | 补充图表和备查材料，备注标明出处及对应关系 |

标题、正文、示意图和讲稿可编辑。原论文图作为可替换的图片保留，图中曲线及数据点不能直接编辑。请在汇报前对照原文复核图注、样本量、统计量及图像使用许可。

## 本地脚本

使用 Python 3.10 或更新版本。需要在执行脚本的环境中安装依赖。

```sh
python -m pip install python-pptx Pillow pypdfium2
```

- [阅读与证据核对](skills/research-journal-club/references/reading.md) 说明怎样区分原文结果与作者推断。
- [制稿输入示例](skills/research-journal-club/references/plan.md) 给出图文、分图位置和讲者备注的写法。示例中的图片路径需要换成自己的文件。
- [制稿与检查](skills/research-journal-club/references/production.md) 说明 PDF 取图、生成演示文稿及检查方法。单独的脚本不会自动完成全文解读。
- 预览可使用 Windows PowerPoint 配合 `pywin32`，或 LibreOffice 配合 `pypdfium2`。备用 Node 渲染器依赖特定环境中的 `@oai/artifact-tool`，不随项目分发。

## 可选的分图检查

在 [制稿输入示例](skills/research-journal-club/references/plan.md) 中查看 `panels` 和 `must_show` 的示例。使用 Node.js 18 或更新版本即可检查已标注的分图和页面读数，无需安装额外的 npm 包。旧计划无需改动。以下命令在项目根目录执行。

```sh
node skills/research-journal-club/scripts/check-panels.mjs work/plan.json
node --test tests/check-panels.test.mjs
python -m unittest discover -s tests -p "test_*.py"
```

该检查读取制稿计划。成稿仍需运行 `audit.py` 并对照原文逐页查看。

项目不附论文 PDF、原图、样张或个人研究数据。示例中的 CC BY 4.0 说明仅涉及所引用的论文图。项目代码未另行指定许可证。

## 文件校验

技能 ZIP 的 SHA-256 为 `0BDF630D4F64FDF4E4674C011EA82A7C4457DD99D81D641BFE5FA41FD82AF1EA`。

Windows 安装程序的 SHA-256 为 `B2A477B8BD1B313BB899FE9A076E14B203567D2B8141FD9911F741425AD4A7CF`。
