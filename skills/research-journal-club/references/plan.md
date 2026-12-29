# 从论文到可编辑幻灯片

以下命令用 PowerShell。先在技能目录运行 `$s = (Resolve-Path -LiteralPath .\scripts).Path`，再切换到技能目录外、本次汇报专用的工作目录。下文的 JSON 均保存为 UTF-8，不要复制代码围栏。需要 Python 3.10+、python-pptx、Pillow，读取论文还需 pypdfium2。

## 逐图精读模式

正文与补充材料各自运行扫描和裁图。页码、面板字母和分母以原件为准。准备以下文件，图片使用相对于计划的路径。每页的 `notes` 填可直接讲述的中文，另起段加易混淆处、必要的备答、时间进度、原文定位和许可。将图注坐标、分母和英文小标题留在计划或备注中。录入图号时同时看图面与方法，作者自引有误时在备注中写清两处出处和核查结果。

```json
{
  "paper": "Weigelin et al., Nature Communications (2021)",
  "evidence": [
    {"ref":"Fig. 5","source":"主文第 6 页，图 5a–e","status":"verified","pages":[1],"files":["figures/fig5.png"]},
    {"ref":"Fig. S2l","source":"补件第 3–4 页","status":"verified","pages":[1]}
  ],
  "slides": [{
    "layout":"result","section":"Result 5","figure":5,
    "title":"累加性细胞毒作用",
    "images":[{"file":"figures/fig5.png","alt":"原图 5a–e，靶细胞钙信号、生存曲线和杀伤效率"}],
    "points":[
      ["a　同一靶细胞的连续成像", "用 GCaMP6s 延时成像追踪 B16F10/OVA 细胞，以短暂的钙内流标记穿孔素相关事件。两个 OT1 细胞先后接触同一靶细胞，靶细胞出现多次钙峰后凋亡。"],
      ["b、c　既往损伤与凋亡时间", "以末次钙峰为时间零点，按此前的钙峰数分为 0、1、2 和 ≥3 次四组。此前有 ≥2 次钙峰的靶细胞凋亡更快（四组总体 log-rank P = 0.000031）。为模拟各次打击独立致死，分别打乱相邻钙峰的间隔和末次钙峰至凋亡的等待时间，四组生存曲线差异不再显著（P = 0.22）。"],
      ["d　损伤效应的半衰期", "5 次实验共记录 124 次穿孔素相关事件和 63 次凋亡。Cox 模型假设每次打击造成等量损伤，损伤可累加并随时间指数衰减。模型估计一次损伤对凋亡风险的影响经过 56.7 分钟减半（95% CI 33.1–112.2 分钟）。"],
      ["e　效靶比与杀伤效率", "效靶比由 1∶16 提高至 1∶2，平均杀伤率由 16.5% 升至 80.7%。在已凋亡的靶细胞中，接触过多个 CTL 的比例也随之升高。固定野生型 OT1 数量后再加入穿孔素缺失的 OT1，杀伤率未显著升高（补图 2l）。"]
    ],
    "source":"Weigelin et al. Nat Commun (2021)  doi.org/10.1038/s41467-021-25282-3",
    "notes":"先看灰线的 0，意思是末次事件之前没有其他事件。蓝线和红线代表此前已有至少两次事件的细胞。请比较随机置换后四条曲线的位置。\n\nFig. 5，主文第 6 页。对照见 Fig. S2l，补件第 3–4 页。原图裁切，CC BY 4.0 https://creativecommons.org/licenses/by/4.0/"
  }]
}
```

- `evidence` 为整份计划的来源清单，正式逐图稿填写。每条 `ref` 唯一并原样写入指定页备注，`pages` 是从 1 开始的实际放映页序，`files` 列出该图实际使用的每张裁图，结果页和补图页的每张图片均需绑定已核对的来源。多处使用时合并页序。材料未展示时留空页序并填 `reason`。仅有转述或无法获得分别记作 `text_only`、`missing`，必须填写 `limitation`，不得绑定图片。脚本检查定位和关联，引用真实性人工核对。
- 下列新版式的每页均需 `layout`、`title`、`source` 和 `notes`，页首左侧用 `section`。除封面外建议标题一行。底部仅放短出处。无图的主表请用原生表格。
- `result` 填正整数 `figure` 和匹配的 `section`。普通补证和备查用 `support`，同号续页可写 `section: "Result 5（续）"` 及 `figure: 5`。单独补图写 `section: "补图 3"`，省去 `figure`。主图和续页都要 `images` 和非空的 `points`。按实验问题组织分图说明，能读清的放在一起。复杂控制组按需另续，简单图不凑字数。右栏宽 `right_width` 默认 3.42 英寸，可在 3.33–4.02 间选择。`body_pt` 默认按 10.5、10.25、10 磅尝试适配，过密则报错。用 `key_pt` 调整分图标题，默认 12.5 磅。
- 单图默认等比居中，多图默认并排。复杂分组时给每个图片对象设置 `box`，顺序为左、上、宽、高，单位英寸，原点是幻灯片左上角，画布 13.333 × 7.5。这里和 PDF 裁图坐标含义不同。结果页图片区域 x 从 0.24 到 12.67 减去右栏宽度，y 从 0.82 到 6.95。所有框均不可相交。`labels` 中用 `{"text":"绿色箭头表示 CTL 的钙信号","box":[3.4,4.5,5.5,0.55],"pt":13,"bold":true,"color":"006D66"}` 添加独立说明。用剩余空白放置标签，避开图例、坐标和面板。
- 合并题名和作者介绍用 `profiles`。填 `section`、`journal`、`title`、`subtitle`、`authors`，以及 `profiles` 数组，每位作者写成 [姓名, 署名身份, 单位与简介]。通常 2 栏，允许 1–3 栏。有多位共同作者时可按团队合并，备注保留完整署名及履历出处。禁止加配图、分工表或额外标签。
- `rationale` 用 `points` 传入非空的 [短标题, 依据与解释] 列表。先试一页，按需增加细节。能等高排下时保留等高行，长短段混排时根据标题与正文换行分配高度。默认从 15.4 磅试到 14 磅。显式指定 `body_pt` 时固定该字号（至少 10.5 磅），避免靠缩字硬塞。底部用 `topic` 和 `question` 写明核心科学问题。多页铺垫时，前页可同时省去这两项，将空间留给证据，末页提出问题。原文当前研究的实测结果留到后文。
- `study` 有两种输入。以原文图为主时用 `images` 和可选 `labels`，制图区为 (0.34, 0.96, 12.6, 5.82)。自行绘制时填 `topic`、`steps`、`drawing`、`caption` 和可选 `labels`。原生横排图每行容纳 2–4 个步骤，分阶段绘图时可分别列页。每步传入 [对应图号, 短标题, 对象与观察方式]。图形数组每项为 [从 0 起算的步骤序号, 类型, [x,y,w,h], 六位填色, 可选六位边色]。类型有 dot、line、arrow、lozenge、cap。单位英寸，x 相对该步骤中点，图元水平范围 −1.345 至 1.345。y 相对全页 2.02，范围 0–1.74。例 `[0,"dot",[-0.48,0.20,0.96,0.96],"D7F0EB","007469"]`。步骤中点位于 0.3 + 12.72 × (序号 + 0.5) / 总步数。文字标签沿用全页坐标。页脚写明据原文哪些图或方法整理，避免把示意时序当作实测数值。
- 兼容旧稿或另有要求时，`literature` 用 `title` 写原文题名，`subtitle` 写中文，`authors` 写作者，`journal` 写期刊与年份，可加 `images`、`topic` 和 `caption`。长题名用 `pt`、`subtitle_pt` 调整。作者过多时写第一作者等，并在备注给出完整出处。
- `authors` 和 `context` 用 `columns` 填两组 [主标题, 小标题, 详细说明]，下半页用 `topic` 加 1–4 组 `rows`（每组 [项目, 内容]）。`key_width` 指项目栏宽，默认 3.74 英寸。
- `interpretation` 用于讨论，用 `points` 写编号要点，通常四点，可合并或展开，明确说明局限性。可用 12.5–14 磅正文、15 磅小标题。兼容早期设计页，可配左图及 `left_width`（3.5–7.8 英寸），左图区域从 (0.36,0.98) 开始，高 5.84 英寸。`evidence_table` 用 `table` 和可选 `weights`、`body_pt` 生成原生表格。图表标题和分组应连同来源一起核实。

## 复杂主图分组检查

对需要拆页讲解的图，先对照原图和图注列出分图字母。以每个问题涉及的对象、技术、对照、定量结果和解释为一组。先安排主讲分图，再加备查全图。换人群、换读数或换对照时可另开同号续页。下例只展示字段关系，数字为演示数据，补齐图片、讲稿、标题、图源和备查说明后再制稿。

```json
{
  "evidence": [{
    "ref": "Fig. 3", "source": "正文第 6 页", "status": "verified",
    "panels": ["a", "b", "c"], "pages": [1, 2, 3],
    "files": ["ab.png", "c.png", "whole.png"]
  }],
  "slides": [
    {
      "layout": "result", "figure": 3, "section": "Result 3",
      "images": [{"file": "ab.png", "panels": ["a", "b"], "must_show": ["18/24"]}],
      "points": [["a、b　检测结果", "按预设阈值判断，18/24 人检出应答。"]]
    },
    {
      "layout": "result", "figure": 3, "section": "Result 3（续）",
      "images": [{"file": "c.png", "panels": ["c"], "must_show": ["9/12"]}],
      "points": [["c　复测", "12 名有随访样本者中，9/12 人仍有应答。"]]
    },
    {"layout": "support", "section": "备查 1", "images": [{"file": "whole.png"}]}
  ]
}
```

- 在需要逐项核对的 `evidence` 条目中填写 `panels`，列出预期主讲的全部分图，逐个写字母。主图与扩展图分开登记。将本页首次详讲的字母写入相应图片的 `panels`。同一分图多次出现时只标一次，备查全图和重复图例不标。图拆成多个文件时把字母标在主体图片上。
- `must_show` 可选。填入能改变判断的读数、分子与分母或短语。检查程序在同页的结果说明或独立标签中逐项查找，支持分数斜线两边的空格。表述请与页面保持一致。只在图片、脚注或备注里出现的值不计。手动核实分母身份、单位、时间点及数据原意。
- 使用 Node.js 18 或更高版本运行 `node "$s/check-panels.mjs" work/plan.json`。输出逐分图与页序的对应关系。工具仅检验已标注的 `study` 和 `result` 页面，不读图像像素。它能发现漏项、重复项、来源页号不匹配和必显读数缺失，无法发现原始清单本身的漏项。若未标注或未安装 Node.js，按原图和对照表逐项复核即可。原有 Python 制稿与成稿审计照常运行。

以下保留其他版式和独立制作示例，方便沿用旧稿、临床数据表或快速讨论。

## 先试一页，无需 PDF

将下段保存为 `plan.json`。这是一张讨论页，使用 AMPLIFY-7P 的已发表数据。单独运行可以检查文本和原生演讲者备注。

```json
{
  "paper": "AMPLIFY-7P",
  "running": "George et al. · Nature Medicine",
  "slides": [
    {
      "layout": "discussion",
      "section": "结果解读",
      "title": "两个风险比回答了不同的问题",
      "rows": [
        ["随机分组", "接种组 96 人，观察组 48 人。无病生存期差异未达统计学显著性（HR 0.85）。"],
        ["接种组内比较", "按免疫应答强度分组，74 人与 16 人的比较显示高应答组无病生存期更长（HR 0.22）。"]
      ],
      "source": "Fig. 2a, 5j · DOI 10.1038/s41591-026-04734-7",
      "notes": "先看第一行，144 人按随机分组比较。到了第二行，观察组已经不在里面了。这里比较的是 90 名接种者的应答强弱。\n\n追问　能否把 0.22 解读成疫苗降低了 78% 的风险？\n备答　不能。应答强弱是接种后观察到的，两组没有按应答水平随机分配。"
    }
  ]
}
```

```powershell
python "$s/deck.py" plan.json talk.pptx
python "$s/audit.py" talk.pptx --plan plan.json --out audit.json
```

## 加入论文原图

以同一论文的 PDF 为例，将本地副本命名为 `paper.pdf`。先运行 `python "$s/paper.py" scan paper.pdf scan`，看 `scan/pages-01.jpg` 定位，再打开单页核对。双栏混排可加 `--columns 5 8` 对照左右栏。扫描件须另读原图，工具不做 OCR。

下面是 `crops.json` 的示例。此版 PDF 的第 9 页上方左侧是 Fig. 5a，左侧偏下是 Fig. 5j。换版或多了封面就要重新量位置。

```json
[
  {"id": "fig5a", "page": 9, "box": [0.097, 0.061, 0.287, 0.269]},
  {"id": "fig5j", "page": 9, "box": [0.096, 0.484, 0.472, 0.679]}
]
```

`page` 从 PDF 第 1 页起算。`box` 按左、上、右、下填写，以页面左上角为原点，横坐标除以页宽，纵坐标除以页高。例如宽 1000、高 1400 像素的页面，从 (100, 140) 裁到 (800, 700)，填 `[0.1, 0.1, 0.8, 0.5]`。`id` 以字母或数字开头，后续可用下划线和短横线，避免重名。

运行 `python "$s/paper.py" crop paper.pdf figures crops.json --dpi 300`。先看 `figures/crops-01.jpg` 和两张 PNG，逐项核对图号、坐标、组别及图例。`figures/assets.json` 记录页码和裁剪范围。其他论文另用新目录。

将下段保存为 `figures-plan.json`，用上面两张 PNG 排一页。正式汇报可将此页对象放入主计划的 `slides` 数组，接在随机比较的原图之后。

```json
{
  "slides": [
    {
      "layout": "pair",
      "title": "接种组内，较强的 T 细胞应答与较长的无病生存期相关",
      "images": [
        {"file": "figures/fig5a.png", "caption": "免疫应答比例", "alt": "接种组可评价者的两种应答口径"},
        {"file": "figures/fig5j.png", "caption": "按应答强度分组的无病生存曲线"}
      ],
      "weights": [1, 2],
      "source": "Fig. 5a, j · George et al. · DOI 10.1038/s41591-026-04734-7",
      "notes": "左边两张饼图用的是同一批 90 人。上面看有没有应答，下面看是否超过基线的 9.17 倍。右图沿用下面这个分组。红线代表超过阈值的 74 人，蓝线代表另外 16 人。这里能看到相关性，仍需回到随机比较来评价接种获益。"
    }
  ]
}
```

```powershell
python "$s/deck.py" figures-plan.json figures-talk.pptx
python "$s/audit.py" figures-talk.pptx --plan figures-plan.json --out figures-audit.json
python "$s/preview.py" figures-talk.pptx preview
```

## 如何换版式

每页写 `layout`、`title`、非空 `notes`。有图必写 `source`。把 PNG 或 JPEG 放在计划所在目录或子目录，填写相对路径，Windows 路径可使用正斜线。这样质检程序可以按嵌入顺序核对图片文件内容。其他图片路径需要人工复核。非封面页可选 `section`、`summary`。

| 版式 | 需要提供的内容 |
|---|---|
| `cover` | 可加 `subtitle` 和 `question`。提供图片时首图占用问题区域。 |
| `hero`、`pair`、`panels` | `images` 依次排开，适合单图、双图和多图。可用文件名或上例的图片对象。`weights` 给每图一个正数，按比例分配宽度。 |
| `focus`、`model`、`background` | 一张图和 `points`，填 1–3 组 `["小标题","解释"]`。图宽 `figure_width` 可设为 3.1–8.7，默认 7.5。 |
| `question`、`design`、`discussion`、`closing`、`appendix` | `rows` 采用第一例的格式，1–4 行。需要图片的备查页可用 `hero` 并在 `section` 标明“备查”。 |
| `table` | `table` 是各行等长的二维数组，首行为表头。可用 `weights` 指定各列宽度比例。 |

根对象可选 `font`、`accent`（如 `007468`）和 `template`。模板需为保留母版、无幻灯片的 16:9 副本，可用从 0 开始的 `blank_index` 选择版式。编辑已有幻灯片另行处理。

输出用新文件名，只有更新自己生成的草稿才加 `--replace`。出现溢出时先合并重复内容、调整版面，仍难读再按问题拆页。脚本不会自行插入或删除幻灯片。质检按放映顺序比对计划，调序后同步修改计划。预览目录须新建或为空，打开 `contact.jpg` 和单页 PNG 检查。只有结构检查通过时，仍需说明哪些页面尚未实际渲染。
