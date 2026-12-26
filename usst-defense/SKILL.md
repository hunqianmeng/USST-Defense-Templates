---
name: usst-defense
description: Use the 50 University of Shanghai for Science and Technology (USST, 上海理工大学, 上理工) PowerPoint templates to make editable .pptx files for a topic, outline, tables, research, course talk, club event, project pitch or status report. Trigger when the user asks for an 上理工 PPT, a numbered design from this repository, or a presentation using these templates. A thesis is optional.
---

# 用上海理工大学模板制作 PPT

以本文件所在的目录为工作入口。单款包的需求保存在上一级的 `TASK.txt`，此时只使用包内指定款。读取用户给出的主题、材料、约束和具体模板偏好。已有主题即可动笔。只有完全不知道讲什么时才询问主题。默认沿用用户语言，未给页数时根据内容取舍。

## 选款和结构

- 用 `python scripts/build.py --list` 或 `--list --tag 校园活动` 看选项。可按编号、名称或英文代号选款。详见 [templates.json](references/templates.json)。
- 正式场合可以用 01 湛恩红金，长题名可用 26 思晏红金，项目汇报可用 04 新馆青阶，观察活动可用 10 银杏物候。服从用户指定的编号。
- 先规划每页要说明的内容。周报把成果、问题、下一步说清楚。课程讲解给出例子和练习。活动策划交代时间、步骤和分工。答辩以问题、方法、证据和局限为主。
- 不自动添加论文、导师、作者、日期、所属单位或虚构成果。事实来源不够时改成方案或待验证的问题。对明确要求的演示数据做醒目标注。

## 生成与交付

1. 读 [FORMAT.md](references/FORMAT.md) 选择版式和字段。例子有 [短讲](references/shortTalk.json)、[课程](references/lesson.json)、[周报](references/weekly.json)、[活动](references/activity.json)、[路演](references/pitch.json)、[校史分享](references/archiveTalk.json)。用独立工作文件保存 UTF-8 JSON，替换示例材料。按用户要求写讲者备注。
2. 计算页数。封面自动生成，目录每 4 节 1 页，`slides` 每项 1 页，`closing` 可追加 1 页。短讲可省去目录和结束语。
3. 使用本地空白模板。脚本会先找 `assets/templates/`，再找仓库的 `../templates/`。需要时按索引中的 `download` 获取指定款空白文件，使用 `--template-file` 指定位置。脚本本身不联网，不需要第三方 Python 包。
4. 执行命令。文件名和目录可改，避免覆盖素材。生成器若给出页码和字段提示，精简内容或重新分页后重试。
5. 逐页核对标题和要点、表格数字、图表单位、引用及备注。有渲染工具时查看画面，尤其长题名、双栏、图注和表格。结构检查不能代替目视检查。
6. 返回可下载的 `.pptx`，说明模板和页数。有实际限制或信息缺口时一并说明。勿披露或上传用户的私有材料。

```bash
python scripts/build.py --input content.json --output talk.pptx
python scripts/build.py --check talk.pptx
```

若环境只能输出文本，直接说明限制，给出完整的内容 JSON 和执行命令。校标使用以学校现行规定为准，保留原始比例与来源说明。
