# 从资料生成 PPT

1. 先确定模板和 LOGO。用户指定参考 `.pptx` 时，先完成 [模板制作和预览审核](template-workflow.md)。没有自有模板时，请用户在下方三套中选择，并询问是否有专属 LOGO。用户可随模板选择一起上传。
2. 按用户授权读取本地资料。用 [SlidePlan 契约](slide-plan.md) 组织内容和证据，保留实际数字、单位、引用和图片对应关系。用户已分好页或给出 SlidePlan 时沿用其结构。正文使用用户要求的语言，`--language chinese|english` 控制渲染器生成的固定标签。自制模板里直接保留的静态文字使用原文。
3. 将草稿保存到用户项目，例如 `汇报.slide-plan.json`。向用户展示逐页标题、关键内容、对应数据和原图，链接 JSON。等待用户确认。用户反馈后更新 JSON，再展示实质变化。用户已明确给出审核通过的 JSON 时可直接使用。
4. 用确认的 JSON、模板和 LOGO 渲染。返回可编辑 PPTX 和 JSON。根据命令输出中的 `visualReviewSlides` 与报告定位需要手动调整的页。若模板省略了独立目录页，按报告 `pages` 的输出顺序报实际页码。渲染器的覆盖检查和实际打开预览各有结果，分别陈述。

## 查找与使用模板

`<skill>` 是当前技能目录。命令中的相对输入和输出路径从用户当前工作目录解析。

三套都是通用学术模板，可用于答辩、科研汇报和学术会议报告。请用户按喜欢的版式选择。

| 内置模板 | 版式特点 | 命令参数 `--theme-pack` |
|---|---|---|
| 简约留白 | 大面积留白、细线装饰、独立目录页 | `formal-defense-blue` |
| 横幅封面 | 封面用横幅突出主标题，正文标题下方有横线 | `funding-academic-red` |
| 通栏色带 | 正文标题和编号置于通栏色带中 | `forum-academic-red` |

```text
node "<skill>/scripts/run-cli.mjs" template list
node "<skill>/scripts/run-cli.mjs" template info --theme-pack formal-defense-blue
node "<skill>/scripts/run-cli.mjs" render --input "汇报.slide-plan.json" --theme-pack formal-defense-blue --output "汇报.pptx" --language chinese --logo-mode upload --logo "实验室标志.png"
```

列表先显示三套内置模板，再列出用户项目 `templates/` 中已保存的 ThemePack。也可以传 `--library "<用户模板库>"`。模板列表中 `available` 为真的项可选。使用自制模板时，给 `--theme-pack` 传入目录，例如 `templates/my-theme`。

- 用户上传专属 LOGO 时使用 `--logo-mode upload --logo "<本地图片>"`。支持 PNG、JPEG、WebP 或 SVG，文件最大 5 MiB。
- 自制模板有获准复制的原 LOGO 时，用 `--logo-mode template`。内置模板在用户明确选用且获准使用其原 LOGO 时也可用该模式。
- 用户选择不放 LOGO 时使用 `--logo-mode none`。使用内置模板且未提供自己的 LOGO 时也用这个模式。

配色用 `--theme-color red|blue|green|purple`，以 `template list` 中的颜色为准。内置模板可直接使用。用户已有其他授权模板库时，把授权资产放入对应模板的 `assets/`。对分开放置的模板和资产，用 `template list --library "<模板目录>" --asset-root "<按模板 ID 分目录的资产库>"`，渲染时按列表给出的目录传入 `--theme-pack` 和 `--asset-dir`。

可以用 [示例 SlidePlan](../examples/synthetic.slide-plan.json) 预览模板。
