# 在这个仓库中制作演示文稿

用户要用这里的款式做 PPT 时，先读 [AI.md](AI.md) 和 [usst-defense/SKILL.md](usst-defense/SKILL.md)。题目、材料、页数、风格遵循用户当前要求。项目汇报、课程讲解、社团活动和学术答辩都适用。

- 在 [索引](usst-defense/references/templates.json) 中找编号、中文名或用途，按 [格式](usst-defense/references/FORMAT.md) 写内容 JSON。
- 用 `python usst-defense/scripts/build.py -i content.json -o output/talk.pptx` 生成成品，再用 `--check output/talk.pptx` 核对。不改动原始模板。
- 保留模板的可编辑母版、矢量图形、表格和图表。只写有依据的内容，不把示例数据当成项目成果。
- 用户未要求发布时，仅在本地交付文件。不要把私人资料写入仓库历史。
- 修改生成器时，用 `python -B -m unittest discover -s tests` 验证。
