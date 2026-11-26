---
name: scholarly-pptx
description: Create editable academic PowerPoint decks from research materials and reusable templates, or turn an authorized reference PPTX into a reusable local ThemePack. Use for research talks, lab meetings, thesis defenses, or 论文汇报、组会、开题答辩、学术会议、学术PPT模板制作和审核SlidePlan.
---

# Scholarly PPTX

## 先确定模板和 LOGO

用户要做 PPT，且尚未指定模板时，第一轮先问是否有自有模板或参考 PPTX，并同时提供三套通用学术模板。按展示名和版式特点介绍，模板 ID 用于运行命令。等用户选定后再整理逐页内容。对用户已提供的文件和选项直接使用。

> 你有指定的 PPT 模板或参考稿吗？有的话请上传 `.pptx`，也可以提供之前保存的模板目录。没有的话，可以在 **简约留白、横幅封面、通栏色带** 中选一种你喜欢的版式。三套都适合答辩、科研汇报和学术会议报告。如果你有专属 LOGO，可以一并上传。

- **用户提供模板或参考 PPTX**。能复用的参考稿 LOGO 直接保留在原来的位置。参考稿没有 LOGO、LOGO 不能复制或未经授权使用时，问用户是否上传专属 LOGO。按 [参考稿制模板](references/template-workflow.md) 制作可编辑预览，交给用户审核，根据反馈调整。用户确认后保存模板供以后直接复用。已经确认过的模板可直接使用。只做模板时，到模板确认后结束。
- **用户选择内置模板**。三套模板均支持中文、英文。询问是否有专属 LOGO，请用户上传 PNG、JPEG、WebP 或 SVG。使用上传的 LOGO，用户无专属 LOGO 时出无 LOGO 版。用户明确指定并有权使用模板自带 LOGO 时可沿用。按 [从资料生成 PPT](references/content-workflow.md) 查模板和渲染参数。

## 审核逐页内容，再生成 PPT

模板与 LOGO 确定后，按 [从资料生成 PPT](references/content-workflow.md) 保存并展示逐页方案（SlidePlan JSON）。对新写或实质修改的 SlidePlan 等用户确认，再用选好的模板渲染。用户已明确提供审核通过的 JSON 时直接使用。

从实际加载的 `SKILL.md` 所在目录定位 `scripts/run-cli.mjs` 和 `runtime/`。运行命令时保留用户的项目工作目录。模板库存放在用户项目或其指定的目录，生成的文件写到用户指定或当前项目内的输出位置。

渲染器使用现有确定性版式。让文字、数字和论文图片来自确认的 SlidePlan，保留原图比例和原生 PPTX 对象。交付时链接 PPTX 和对应的 SlidePlan。若报告指出需人工调整，说明页号和具体问题，仍交付可编辑初稿。
