# Scholarly PPTX

用一个本地 Agent 技能，从研究资料和参考 PPTX 制作可编辑的学术演示文稿。可使用三套内置模板，也可以把自己的参考 PPTX 做成可复用模板。

## 从 GitHub 安装

需要 Node.js 22.20+ 或 24，以及 pnpm 11。在你的项目目录运行以下命令，并选择使用的 Agent。

```bash
npx skills add Imalwayshere/scholarly-pptx --skill scholarly-pptx
```

在安装后的 `scholarly-pptx/runtime/` 目录运行 `pnpm install --prod --frozen-lockfile`。也可以把这两步交给 Agent 执行。

## 用 ZIP 安装

从 [GitHub Releases](https://github.com/Imalwayshere/scholarly-pptx/releases/latest) 下载安装包。

需要 Node.js 22 或 24，以及 pnpm 11。解压后把整个 `scholarly-pptx/` 文件夹复制到所用 Agent 的技能目录。在复制后的 `scholarly-pptx/runtime/` 目录运行一次 `pnpm install --prod --frozen-lockfile`。

| Agent | 个人安装 | 当前项目安装 | 调用 |
|---|---|---|---|
| Codex | `~/.agents/skills/` | `.agents/skills/` | 桌面端选 `@scholarly-pptx`，CLI 用 `$scholarly-pptx` |
| Claude Code | `~/.claude/skills/` | `.claude/skills/` | `/scholarly-pptx` |

如果刚安装后列表未显示，重新打开本地项目的会话。通过 `scholarly-pptx` 一个入口说明要做什么。

- “根据 `汇报资料.md` 做一份学术汇报。” Agent 会先询问是否有自有模板，同时给出三套内置模板。如果选用内置模板，它会询问是否上传专属 LOGO。
- “用 `参考稿.pptx` 的风格做 PPT。” Agent 会先制作模板预览供你审核和修改。参考稿里获准复制的 LOGO 会直接沿用。没有可用 LOGO 时，可上传自己的图片。

完成模板选择或预览审核后，Agent 会交付逐页内容方案，确认后再生成可编辑 PPTX。

## 三套内置模板

简约留白、横幅封面、通栏色带是三套通用学术模板，都适合答辩、科研汇报和学术会议报告，支持中文、英文和专属 LOGO。默认安装包使用无品牌版。项目方授权范围内的本地版使用原版素材，限授权环境安装。

本地渲染器无需模型密钥或后端服务。可按 [模板使用说明](references/content-workflow.md) 试用合成 SlidePlan 或使用之前保存的模板。用户模板、LOGO、输入文件和结果留在用户工作目录。

GenOffice 的来源、固定提交、许可证和本地补丁见 [GenOffice 目录](runtime/third_party/genoffice/)。
