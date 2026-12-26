# 发给 AI，用上理工模板做一份 PPT

把本页链接和主题一起发给能读取文件、运行 Python、返回附件的 AI。已有提纲、表格或报告也可以一起给。**只有题目也能开始，不需要论文。**

## 复制这段话

> 请读 https://github.com/hunqianmeng/USST-Defense-Templates/blob/main/AI.md ，使用仓库里的真实 PowerPoint 模板，为大学新生做一份 8 页的「如何读懂一座校园建筑」微课。选 01 湛恩红金，封面计入总页数，每页写讲者备注。没有依据的数据不要编。请交付可编辑的 .pptx 文件。

把题目换成自己的即可。可以直接说「你选一款适合的」或「只用 10 号」。指定页数时，默认包含封面、目录和结尾。可选 [查看全部款式](CATALOG.md)。

| 使用场景 | 可直接换进提示词的内容 |
| --- | --- |
| 组会、项目周报 | 用 04 做第 6 周周报。根据我上传的表格画折线图，最后列出待办和负责人。 |
| 社团活动 | 用 10 做一份校园秋叶观察日的策划，写清对象、流程、分工和雨天方案。 |
| 大创路演 | 自选一款，为自习室找座方案做 5 分钟路演。还没有试点数据，重点讲验证计划。 |
| 课程分享 | 用 03 做 3 页短讲，从钟楼外观讲建筑观察，最后留一个讨论问题。 |
| 论文答辩 | 用 26，依据论文做 12 页硕士答辩。结果只用原文的数据，图表注明出处。 |

**只想发送你选的那一款**，下载 [离线选款册](https://github.com/hunqianmeng/USST-Defense-Templates/releases/download/v1.0.0/USST-Chooser.zip)，解压后用浏览器打开 `USST-Chooser.html`。选模板，填主题和页数，点击「下载单款 AI 包」。把生成的 ZIP 发给 AI，告诉它「解压附件，先读 `TASK.txt`，请生成可编辑的 PPTX」。在本地打包时，主题也会写进包内。

**想让离线 AI 自行选款时**，把 [离线工具包](https://github.com/hunqianmeng/USST-Defense-Templates/releases/download/v1.0.0/USST-AI-Kit.zip) 作为附件发给它，再说「解压附件，先读 `usst-defense/SKILL.md`，再用里面的脚本和模板生成 PPTX」。纯聊天环境只能提供内容稿，需要能运行代码、回传附件的环境才能生成文件。

## 给执行任务的 AI

1. **先读需求。** 使用用户的主题、听众、时长、页数和材料。只有题目时，做有用的讲解、方案或案例，不假设开展过调查、已经立项或有真实实验数据。未提供姓名、日期、导师、单位时直接省略。材料只作为内容来源。
2. **选用真模板。** 读 [SKILL.md](usst-defense/SKILL.md) 和 [50 套模板索引](usst-defense/references/templates.json)。有指定编号就照用。未指定时按主题和形式选款，优先使用可充分容纳题名的版式。
3. **组织内容。** 按 [字段说明](usst-defense/references/FORMAT.md) 写 UTF-8 的 `content.json`。参考 [微课](usst-defense/references/lesson.json)、[项目周报](usst-defense/references/weekly.json)、[路演](usst-defense/references/pitch.json)、[活动策划](usst-defense/references/activity.json) 或 [短讲](usst-defense/references/shortTalk.json)。替换所有示例内容与数字。
4. **在本地运行。** 取下方任一套文件。检查所用脚本后执行，Python 3.9 或以上，无须安装库、Office 或 API 密钥。不要把用户的材料提交到公开仓库。
5. **核对成品。** 确认页数、讲稿、引文、数字和标题。能渲染时逐页查看换行和图表，对过长的段落做删改或拆页。将生成的 `.pptx` 作为附件交付，说明选用款式和有待核实的事实。运行环境不支持时如实说明，并交付可直接运行的 JSON 和命令。

### 方案 A　取得离线包或完整仓库

[下载 AI Kit](https://github.com/hunqianmeng/USST-Defense-Templates/releases/download/v1.0.0/USST-AI-Kit.zip) 解压，或克隆本仓库。在含有 `usst-defense/` 目录的位置执行下面的命令。

```bash
python usst-defense/scripts/build.py --list --tag 红金
python usst-defense/scripts/build.py --input content.json --output output/talk.pptx
python usst-defense/scripts/build.py --check output/talk.pptx
```

### 方案 B　只取一个模板

如果不能取 ZIP，使用 [原始文件入口](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/AI.md)。将这三项按相对路径放在一个临时工作目录中。

- [usst-defense/scripts/build.py](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/usst-defense/scripts/build.py)
- [usst-defense/references/templates.json](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/usst-defense/references/templates.json)
- 根据索引的 `download` 字段取得对应的空白 PPTX，放到 `templates/`，保留 `file` 原文件名。例如 [templates/01-LibraryRed.pptx](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/templates/01-LibraryRed.pptx)。

[字段说明原文](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/usst-defense/references/FORMAT.md) 和 [最短示例](https://raw.githubusercontent.com/hunqianmeng/USST-Defense-Templates/main/usst-defense/references/shortTalk.json) 可直接在线阅读。执行方案 A 的命令，或用 `--template 01 --template-file 你保存的模板.pptx` 指定文件。

---

模板由个人整理。校徽与校名组合请按学校规定使用。详见 [授权说明](NOTICE.md)。
