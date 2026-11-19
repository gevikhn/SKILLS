# SKILLS

可用于 ChatGPT、Codex 和 Claude Code 的技能集合。安装 **Gevikhn Skills** 插件即可获得本仓库的全部技能。

| 技能 | 用途 |
| --- | --- |
| [astra-prompt-review](skills/astra-prompt-review/SKILL.md) | 按 GPT-6.2 Astra 指南评审和改写提示词，保留明确要求，必要时澄清。 |
| [gh-pr-review-threads](skills/gh-pr-review-threads/SKILL.md) | 使用 GitHub CLI 和 `gh-pr-review` 扩展处理 PR 审查讨论。 |
| [vsdx-diagram-converter](skills/vsdx-diagram-converter/SKILL.md) | 将 draw.io、Mermaid 或参考图转换为可编辑的 Visio 图。仓库附带的转换脚本需要 Windows 上的 Microsoft Visio。 |

## 在 Codex 或 ChatGPT 桌面端安装

```sh
codex plugin marketplace add gevikhn/SKILLS
codex plugin add gevikhn-skills@gevikhn-skills
```

添加市场后，也可重启 ChatGPT 桌面端，在 Work 或 Codex 的插件目录中从 **Gevikhn Skills** 市场安装同名插件。更新市场可运行 `codex plugin marketplace upgrade gevikhn-skills`。

在 Codex 中可用 `$gevikhn-skills:astra-prompt-review` 直接调用提示词评审技能。

## 导入 ChatGPT 工作区

工作区管理员在 **Admin Console → Plugins → Add → Import marketplace** 中填写 [仓库地址](https://github.com/gevikhn/SKILLS)。Path 留空，分支留空即跟随默认分支。导入后，按工作区的安装策略启用 **Gevikhn Skills**。

## 按技能安装

也可以把 `skills/` 下所需的完整技能目录复制到 Codex 或 Claude Code 的技能目录。维护此仓库时，把新技能放在 `skills/<name>/SKILL.md`，所需脚本和参考资料随技能目录一起提交。发布更新时递增根目录 `plugin.json` 的版本号。
