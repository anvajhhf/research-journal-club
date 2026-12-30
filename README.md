# 科研文献精读与汇报

把生物医学论文、原图和补充材料整理成中文组会汇报。按论文 Results 的顺序讲图，保留关键对照、方法和定量结果，逐页附中文讲稿。适用于实验研究、临床试验、免疫学和组学论文。

[下载技能 ZIP](https://github.com/anvajhhf/research-journal-club/raw/refs/heads/main/research-journal-club.zip) · [下载 Windows 安装程序](https://github.com/anvajhhf/research-journal-club/raw/refs/heads/main/Install-JournalClub.cmd) · [查看技能文件](skills/research-journal-club/)

## v7 看图读懂研究设计

从原文和补充材料梳理研究问题、实验、结果和作者解释。每组实验交代对象、方法、对照和读数。主讲正文应能独立阅读。默认不加逐页评论，论文报告的局限集中在讨论页。需要批判性评读时可单独指定。

- 首页放期刊原刊头、发表日期、中英标题与作者署名。标明全部通讯作者，选 1–3 位简要介绍。省略卷期和作者分工。
- 背景从引言出发，解释研究对象、已有发现和作者的问题。先试一页，内容需要时再拆页。
- 研究设计优先采用能说明实验过程的原图。若有多条验证路径，可单列前期观察，横向排列筛选步骤，在下方并列说明各项验证比较了谁、测了什么。按论文实际逻辑选择流程图、时间线或分阶段讲解。
- 检查成稿时，让没读过论文、没参与制稿的读者只看放映画面。先在研究设计页停下，复述研究思路，再通读全篇指出关键发现和证据。若读者混淆了对象、对照或图意，修改对应页面并换一位读者复测。
- 结果页用一两句话概括主要发现，再以 A、B、C 等分图逐项说明。也可先呈现对照，最后总结。普通主图保留一页，复杂主图按问题拆成同号续页。关键补图随主图讲解。
- 临床试验分开讲设计假设、实际结果、事后校正和应答者分析。免疫学实验说明阳性判据、各组分母、峰值来源及功能证据的限度。
- 材料从患者换到动物、读数从细胞比例换到绝对数时，正文交代每次比较的对象、分母和限制。影响主结论的补图随结果讲解。
- 文字用黑色，表头用浅灰底，期刊标识和论文图保留原色。演讲者备注只放可直接口述的中文讲稿。英文小节、时间、定位、图源和许可留在制作计划中。
- 通过 `on_slide` 指定必须在正文出现的完整句子。成稿检查会区分只见于备注和完全遗漏的句子。图表读数可用 `must_show` 标记。核对后还要隐藏备注通读，逐页确认结论和证据相符。

## 怎么用

提供论文 PDF、补充材料和汇报时长。例如，可以提出这样的要求。

> 请把这篇论文做成 20 分钟的中文组会 PPT。按原文顺序逐图讲结果，说明各组用了什么方法、怎么比较、得到了什么结果。遇到复杂主图时按实验问题分成同号续页，把决定结论的补图放到对应结果附近，其他补图放在附录。每页写好中文讲稿。

也可以只要求解读一张图、复核统计口径、修改已有 PPT，或准备组会答疑。

## 安装

- **ChatGPT** 在「插件 → 技能 → 添加 → 从电脑上传」选择上面的技能 ZIP。请使用单独的技能压缩包，GitHub 的 Code 菜单下载的是整个项目。具体入口和审核结果以账号为准。见 [官方说明](https://help.openai.com/en/articles/20001066-skills-in-chatgpt)。
- **Windows 上的 Codex** 将上面两个下载文件放在同一目录，保留文件名。检查安装程序内容后双击运行。程序先校验压缩包，再把 12 个文件装到当前用户的 `%USERPROFILE%\.agents\skills\research-journal-club`。也可在该目录打开命令提示符，运行 `Install-JournalClub.cmd /check` 只做预检。
- **其他本地环境** 将 ZIP 中的 `research-journal-club` 文件夹解压到 `~/.agents/skills/`。见 [Codex 技能目录说明](https://developers.openai.com/codex/skills/)。

本机安装和 ChatGPT 账号导入分别管理。安装程序离线运行，更新时请同时下载新版 ZIP 和同版 CMD。程序逐文件校验后，可将完整未改动的 v4、v5 或 v6 自动备份到技能目录之外，再安装 v7。已安装同一版时只做核验。检测到本地修改、额外文件或不匹配的版本时会停止，保留原目录。

## 汇报结构

| 部分 | 重点 |
| --- | --- |
| 题目与作者 | 期刊刊头和日期、中英题名、原文署名及通讯作者简介 |
| 研究背景 | 从引言梳理已知发现、尚未解释的现象和本文提出的问题 |
| 研究设计 | 交代研究起点，按原图逐步说明对象、比较与读数，分清先后步骤和并行验证。仅展示最终机制的图留到讨论 |
| 结果 | 沿用原文小节译题，按主图编号讲解，用简短概括串起分图证据 |
| 讨论 | 按需分点，通常用四点概括主要发现、与既往研究的关系、意义及局限 |
| 附录 | 辅助阅读和答疑的补图、补表及相应讲稿 |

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

技能 ZIP 的 SHA-256 为 `C987ABE9F58F24530FDF50FB098C0BD381233E60A7716A03BF50B8756416130C`。

Windows 安装程序的 SHA-256 为 `111693739BDD2200B1C779BBEDD396DA7AB1C7314962D81EC681D27ACC3EDDF3`。
