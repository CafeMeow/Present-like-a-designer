---
name: design-deck
description: 把建筑汇报内容做成一册能讲的 PPT（含 HTML/PDF 预览）。基于「红线页眉」模板：七档字号、21 种版式、图片不压红线、每页一个结论，并附自动体检脚本。当需要做方案汇报 / 内部评审 / 投标稿 / 政府报审稿，或需要检查已有汇报稿的版式问题时使用。
---

# 汇报稿 Skill

目标只有一个：**去掉 AI 味**。手法不是加装饰，是把每一页都压到「一句判断 + 一个证据」。

模板来源：`assets/master.pptx`（邮政项目方案 v9 原稿，31 MB，一字未改）。
`build.py` 默认以它为底稿：清掉示例页后，正文页用母版的「通用」版式，
红线、页眉三行、结论白底、页码域、主题色与字体全部继承版式，不再由脚本重画；
封面 / 目录 / 满幅页用「空白」版式，构图元素从母版原页整段搬过来。
设计依据见 `references/template.md`，全部数值从文件实测。

## 流程（五步，顺序不能换）

| 步 | 做什么 | 产出 | 不通过就停在哪 |
|---|---|---|---|
| 1 定受众 | 判定四类受众之一，写下他最关心的三件事 | 一句话：`这是给〔谁〕看的，他最想知道〔什么〕` | 判不出来就回去问，不要猜 |
| 2 写主线 | 用一句话压住全篇，再排标题串 | `content.json` 里的 `mainline` + 每页 `title` | 标题串读不成句 → 回到 2 |
| 3 选页型 | 按主线选 21 种版式，标出哪几页是满幅图 | 每页 `type` | 连续 3 页同版式 → 换 |
| 4 生成 | 写 `content.json`，跑 `build.py` | `.pptx` + `.manifest.json` | 跑 `lint.py` 有 error → 回到 2/3 |
| 5 评审 | 机检 + 成对盲测，六维打分 | 评分表与退回清单 | <9 分 → 回到 2 |

一句话主线句式：

> 因为〔前提〕，所以要〔判断〕，办法是〔做法〕，验证靠〔证据〕。

## 八条底线

违反任何一条，稿子作废重做。

1. **不编数字**。没有出处就写「待测算」或给区间并注明口径。
2. **不压红线**。有红线页，图片顶边 ≥ 1.655。
3. **字号只用七档**：40 / 33.25 / 32 / 20 / 18 / 16 / 14，且与角色绑定。
4. **每页一个结论**。一个独立判断，第二个请拆页。
5. **标题写判断句**。名词短语等于没有观点。
6. **图片不拉伸**。照片 `cover` 裁切，图纸 `contain` 留白。
7. **页码连续**。封面不编号，其余逐页 +1 且等于物理页序。
8. **超字数退回**。不缩字号、不加行、不压行距，回内容里删。

## 写作（生成稿与 Skill 自己的文字都适用）

这一条同时约束两处：**PPT 里的字**，和**本 Skill 的说明文字**。
文档、注释、示例、JSON 文案里也不要写路线图口气。

- 禁用「下一步、接下来、后续我们将、首先/其次/最后、最后我想说」这类过渡句。 <!-- selfcheck:ok -->
  要交代后续，直接写**谁 / 在哪个阶段 / 交什么**；凑不出这三样就删掉这句话。
- 步骤用**标题**表达，不用过渡句连接。本节就是例子：八个底线是编号标题，
  不是「首先…其次…最后…」的段落。
- 判断标准：删掉过渡词后没丢信息，说明它本来就不该在。
- 自检：`python3 scripts/selfcheck.py`，扫 Skill 自身文件有没有残留这类词。

禁用词与改写的 20 组对照见 [writing.md](references/writing.md)。

## 四类受众

| 受众 | 主线 | 前 3 页必须出现 |
|---|---|---|
| 业主 / 甲方 | 效果 → 造价工期 → 决策点 → 风险 | 效果图、投资与周期 |
| 政府审批 | 依据 → 指标核对 → 影响 → 承诺 | 编制依据、指标对照表 |
| 内部专业评审 | 问题 → 判断 → 依据 → 做法 → 验证 | 判断句与推导 |
| 投标 / 竞赛 | 解题 → 概念 → 空间 → 技术 → 落地 | 你对题目的回答 |

详见 [audience.md](references/audience.md)。

## 模板要点（详见 template.md）

```
画幅  33.867 × 19.05 cm
红线  y = 1.550，3pt，#C00000，通栏 0 → 33.867
图片  有红线页顶边 ≥ 1.655；满幅页 0,0 → 33.867,19.05 且无红线
页眉  章号 (0,-0.234,2.108,1.476) 32pt 粗红 1.5 字距
      主标题 (2.108,0.210,13.100,1.037) 20pt 粗
      副标题 (15.730,0.295,17.400,1.037) 18pt 右对齐
结论  (0.734,2.110) 16pt 粗红 + 45% 白底 + 1.5 字距，≤26 字
页码  右缘 32.88 底缘 18.97，14pt
栅格  12 栏 / 沟 0.6 / 内容区 0.734–33.133 / 正文 3.500–18.200
```

七档字号的角色绑定由 `lint.py` 强制：
40 封面标题，33.25 目录标题，32 章号与断言句，20 页眉标题 / 目录条目，
18 副标题 / 导语 / 卡片标题，16 结论 / 正文，14 图注 / 表格 / 页码。

## 21 种版式

图为主：`hero-full` `hero-caption` `split-1-3` `split-2-3` `half-top` `half-bottom`
图组：`grid-2` `grid-3` `grid-4` `grid-1-2`
文为主：`statement` `columns-2` `columns-3` `bullets-3` `list-6`
图表结构：`table-full` `table-side` `diagram-center` `timeline`
结构页：`section` `closing`

选择原则：一页一结论 → 有图先想图 → 图页与字页交替 → **不得连续三页同一版式**。
每种的适用与禁忌见 [layouts.md](references/layouts.md)。

## 用法

```bash
# 1. 生成（content.json 见下方 schema）
python3 scripts/build.py examples/curtain-wall/content.json
# → examples/curtain-wall/curtain-wall.pptx + .manifest.json

# 2. 体检：输出 JSON 收据，退出码 0=全过 1=有 error
python3 scripts/lint.py examples/curtain-wall/curtain-wall.pptx

# 3. 导出预览：pptx → pdf → png，逐页对照
python3 scripts/render.py examples/curtain-wall/curtain-wall.pptx
# → examples/curtain-wall/preview/p01.png…

# 4. 重新出图（示例的自绘素材）
python3 examples/curtain-wall/assets/make_assets.py

# 5. Skill 自检：扫本仓库文字有没有路线图口气（生成稿用上面第 2 步）
python3 scripts/selfcheck.py
```

依赖：`python-pptx`、`Pillow`、`PyMuPDF`，导出 PDF 需要 `libreoffice`。

## content.json 结构

```json
{
 "output": "deck.pptx",
 "audience": "内部专业评审",
 "mainline": "一句话主线",
 "pages": [
  {"type": "cover", "title": "…", "info": ["…", "…", "…"]},
  {"type": "toc", "title": "目录", "items": ["…"]},
  {"type": "hero-full", "conclusion": "…", "caption": "图 1 …", "image": "assets/x.png"},
  {"type": "split-1-3", "chapter": "01", "title": "判断句", "subtitle": "限定语",
   "conclusion": "…", "lead": "…", "points": ["…", "…", "…"],
   "image": "assets/y.png", "fit": "contain"},
  {"type": "grid-3", "chapter": "02", "title": "…", "images": ["a.png","b.png","c.png"],
   "captions": ["…"], "points": ["…"], "fit": "contain"},
  {"type": "table-full", "table": {"head": ["…"], "widths": [1,2,2], "rows": [["…"]]}},
  {"type": "closing", "statement": "…", "lead": "…", "caption": "…"}
 ]
}
```

`fit`：照片省略（默认 `cover`），图纸/图解写 `contain`。
图片路径相对 `content.json` 所在目录。

## 体检项（lint.py）

| code | 判据 |
|---|---|
| `canvas` | 画幅是否 33.867×19.05 |
| `size-whitelist` / `size-role` / `size-missing` | 七档 + 角色 + 必须显式 |
| `font-ea` / `font-latin` | 微软雅黑 / Arial |
| `redline-*` | 该有则有、不该有则无、y/粗细/颜色/通栏 |
| `image-cross-line` / `image-over-line` | 图片与红线关系 |
| `image-stretch` | 显示比 ≠ 原图比（>1%） |
| `overflow` / `char-budget` / `page-char` | 溢出与字数 |
| `page-seq` / `page-missing` / `page-offset` | 页码连续 |
| `banned-word` / `emoji` | 禁用词、路线图口气（下一步／接下来／后续我们将／首先其次最后／最后我想说）与表情 |
| `title-noun` / `title-no-claim` / `title-short` | 标题是否判断句 |
| `layout-repeat` | 连续三页同版式 |
| `conc-*` | 结论字号/粗体/颜色/字距/白底 |

收据写到 `<deck>.lint.json`，逐页列出 `code / msg / shape`。

## 文件结构

```
ppt-skill/
├── SKILL.md
├── references/          audience / narrative / template / layouts / writing / imagery / review
├── assets/
│   └── master.pptx      用户原稿，构建底稿（版式、主题、字体、红线全在里面）
├── scripts/
│   ├── build.py         content.json → pptx + manifest，默认打开 assets/master.pptx
│   ├── lint.py          只读体检，输出 JSON 收据
│   ├── render.py        pptx → pdf → png
│   ├── selfcheck.py     扫 Skill 自身文字有无路线图口气
│   └── deckkit/         tokens（常量）/ shapes（基元）/ layouts（21 版式）/ metrics（字宽估算）
└── examples/curtain-wall/  8 页示例 + 自绘素材 + preview + 收据
```

改尺寸只改 `scripts/deckkit/tokens.py`，不在版式里硬编码。
`templates/base.pptx` 是早期从原稿抽出的 4 页精简版，构建已不默认使用，
`--base` 可显式指定，留作对照。

## 验收清单

- [ ] `lint.py` 全过（0 error）
- [ ] `render.py` 出的每页：页眉三行同基线、图片不越线、结论不挡主体
- [ ] 标题串读成一段话
- [ ] 每页只有一个结论
- [ ] 没有任何一处数字说不出出处
- [ ] 六维评分 ≥ 9

## 与模板的偏差

只允许一处有意偏差：**满幅页不画红线**（用户要求）。其余全部按模板实测值，
模板原值本身有缺陷的（封面黑压红对比 3.24:1、副标题贴边余量 0.14mm、
深色图上 45% 白底只有 1.60:1）只登记不改，见
[template.md](references/template.md) 第十节「偏差台账」。

## 已知边界

- 本 SKILL 只管「版式 + 生成 + 体检」，不管内容对错；技术判断仍由人负责。
- 预览用 Noto Sans CJK 替代微软雅黑，行宽略有差异，只用于看版式。
- 21 种版式覆盖常见汇报；出现新结构时先在 `layouts.md` 定义，再进代码，不要临时拼。
