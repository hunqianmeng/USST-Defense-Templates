# 内容文件格式

生成器读取 UTF-8 的 JSON 对象，填入所选模板的原生版式。Python 3.9 或以上，全部依赖来自标准库。脚本处理排版与文件结构，内容由人或 AI 撰写。

## 先试这一个

把下面这段保存为 `content.json`。示例会生成三页，依次为封面、一页正文和结尾。

```json
{
  "template": "01",
  "title": "校园建筑观察入门",
  "occasion": "课程分享",
  "slides": [
    {
      "type": "points",
      "title": "先从三个位置观察建筑",
      "items": [
        ["屋顶", "顺着天际线找出最高点和两侧的转折。"],
        ["入口", "看门洞的位置与两翼是否对称。"],
        ["窗格", "比较相邻两层的开窗节奏。"]
      ],
      "notes": "请听众选一处可以现场验证的细节。"
    }
  ],
  "closing": "你还注意到了什么？"
}
```

在 `usst-defense/` 目录运行

```bash
python scripts/build.py -i content.json -o talk.pptx
python scripts/build.py --check talk.pptx
```

## 整份演示文稿

只有 `title` 和非空的 `slides` 必填。以下都是顶层字段。

| 字段 | 说明 |
| --- | --- |
| `template` | 编号、中文名或英文代号，默认 `01`。带前导零的编号用字符串。 |
| `title` | 封面题目。可用 `\n` 在词组之间换行。 |
| `occasion` | 可选的汇报类型，如「课程分享」「项目复盘」「本科毕业论文答辩」。 |
| `presenter` | 封面署名整行，适合直接写团队名。提供此项时优先使用。 |
| `author`, `author_label` | 个人姓名与标签，默认标签「汇报人」。 |
| `advisor`, `advisor_label` | 可选的第二人及标签，默认「指导教师」。留空时不显示。 |
| `details` | 封面补充信息整行。未提供时按顺序组合 `team`、`college`、`major`、`date` 中有值的字段。 |
| `notes` | 封面讲稿。模板的来源说明会保留在封面备注中。 |
| `toc`, `toc_title` | 目录开关 `true` / `false`，默认关闭。标题默认「汇报提纲」。建议 4 至 6 个汉字。 |
| `slides` | 正文页数组。不要手动塞入封面和目录。 |
| `closing`, `endline` | 有 `closing` 时追加一张结束页，下方可写 `endline`。已用 `thanks` 作为最后一页时不重复添加。 |

**页数**按 1 页封面、可选目录、正文数组长度、可选结束页计算。隐藏页也占一页。要求 8 页时，例如封面 1 页、目录 1 页、正文 5 页、结尾 1 页。

## 正文页

每页写 `type` 和 `title`。类型缺省为 `points`。通用可选项包括 `notes` 讲者备注、`hidden: true` 放映时跳过、`source` 页脚图注或来源。章节过渡页和结束页有独立布局，详细出处优先放在备注或资料页。

| type | 主要字段 | 用途 |
| --- | --- | --- |
| `text` | `body` 一段或多段正文 | 短讲、引入、说明 |
| `columns` | `left`、`right` 两段文字 | 两种方案、两组分工 |
| `points` | `items` 有 1 至 3 对 `[小标题, 说明]` | 要点、观察、结论 |
| `plan` | `items` 同上 | 下一步、风险与应对。01 使用要点版式。 |
| `steps` | `items` 有 1 至 4 对 `[步骤名, 说明]` | 路线、进程。四步最适合横向版式，01 可写 `comment`。 |
| `section` | `title` 为章节名，可加 `summary`、`number` | 单独的过渡页 |
| `formula` | `equation` 公式文本、`meaning` 释义，最多 3 对 `terms`，每对为 `[符号, 解释]` | 可编辑文本，可用 Unicode 上下标。01 另支持 `condition`、`example`，后者会优先于术语列表。 |
| `table` | `rows`，可加 `widths`、`highlight` | 可编辑的原生表格。01 可加 `comment`。 |
| `chart` | `categories`、`series`，可加 `kind`、`unit` 等 | 原生柱状图或折线图，数据保存在内嵌工作簿中。 |
| `references` | `entries` 资料数组，可加 `start` | 一页 1 至 2 条，可点击原文。 |
| `thanks` | `title`、`subtitle` | 自定义结尾，支持 `notes`。 |

### 目录与跳转

给每一节的第一页写 `section`，如 `"section": "本周进展"`，后续页面沿用，直到出现新的节名。该页的 `summary` 是目录副标题。也可以直接插入 `type: "section"` 作为章节的第一页。开启目录时，第一张正文必须能确定节名。每 4 节生成一页目录。放映时点击目录条目进入对应节，点击正文的章节名返回目录。

### 图表

```json
{
  "type": "chart",
  "title": "模拟试点的到场人数逐日增加",
  "kind": "bar",
  "categories": ["周一", "周二", "周三", "周四"],
  "series": [
    {"name": "预约人数", "values": [30, 36, 40, 45]},
    {"name": "到场人数", "values": [22, 27, 32, 36]}
  ],
  "decimals": 0,
  "unit": "人数",
  "metric": "周四到场率",
  "value": "80%",
  "insight": "周四共有 45 人预约，36 人按时到场。",
  "source": "本页为模拟数据。"
}
```

- `kind` 取 `bar`（默认，分组柱形）或 `line`（折线）。`categories` 为 2 至 15 个短标签，`series` 为 1 至 5 个系列。每组 `values` 与类别一一对应，必须为有限数值，遵循 Excel 的 15 位精度限制。
- `decimals` 控制数据标签的小数位数，取 0 至 6。用 `labels` 开关显示标签。默认只在不超过 8 类的单系列柱状图上开启。百分数建议直接用 80 表示 80%，单位标明 %。
- `metric`、`value`、`insight` 为旁边的指标名称、关键数值和一句解释。它们由作者提供，改动工作簿后也要核对正文与这些字段。

### 表格

```json
{
  "type": "table",
  "title": "三组分工",
  "rows": [
    ["组别", "工作", "成果"],
    ["观察组", "记录叶色", "观察表"],
    ["引导组", "确认路线", "路线说明"],
    ["整理组", "汇总记录", "观察简报"]
  ],
  "widths": [25, 40, 35],
  "highlight": 2
}
```

`rows` 第一行是表头，可加 1 至 7 行数据。各行列数相同，共 2 至 7 列。`widths` 为各列的正数权重，省略时根据内容分配。`highlight` 从表头之后的第 1 行开始计数。

### 资料与引文

```json
{
  "type": "references",
  "title": "延伸阅读",
  "start": 1,
  "entries": [
    {
      "title": "湛恩纪念图书馆",
      "author": "上海理工大学建筑遗产网",
      "detail": "建筑介绍",
      "url": "https://buildings.usst.edu.cn/2026/1014/c882a70480/page.htm"
    }
  ]
}
```

`title` 必填，其余可省。链接只接受 HTTP(S) 网址，完整资料会写入备注。超过两条时另开一页，并相应设置 `start`。不能确认的文献不要补造。

## 排版与检查

- 在窄栏版式内，小标题建议 4 至 8 字，每项说明约 20 至 40 字。用 `\n` 另起一行，`\n\n` 分段。长解释放进 `notes`。
- `--template` 可覆盖文件中的款式。`--template-file` 可指定与编号一致的 `templates/` 或 `general/` 空白 PPTX。完整示例和 POTX 不能作为输入模板。
- 已有同名输出时默认拒绝覆盖。`--force` 仅用于确认可替换的输出。生成前会检查输入和版式容量，放不下时根据页码缩短或拆页。
- `--check` 检查文件结构、页面计数和内部关系，不能判断事实或视觉效果。演示前请在目标电脑预览全部页面。
