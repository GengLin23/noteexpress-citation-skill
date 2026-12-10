# NoteExpress 引文编辑 Skill

**把库里的题录变成论文中可更新的引文。** 在 Word 或 WPS 稿件中增删引文、更新文末书目，并保留 NoteExpress 动态域。

`noteexpress-citation` · Codex Skill · `.docx`

[核心功能](#核心功能) · [用法示例](#用法示例) · [离线试跑](#离线试跑) · [版本与验证](#版本与验证)

## 核心功能

| 任务 | 这个 Skill 可以做什么 |
| :--- | :--- |
| **找文献、核对题录** | 查找 NoteExpress 库内文献，查看可访问的附件或笔记。按 DOI、题名、作者和年份匹配，遇到歧义时列出候选。 |
| **新增或修改动态引文** | 给新稿插引文；给旧稿增删、替换、合引或修改引用页码。原稿中有对应书目时，可将普通编号转成动态域。 |
| **更新文末书目** | 在 Windows 上用 Word 或 WPS 的 NoteExpress 加载项刷新引文和书目，或切换 GB/T 7714 等输出样式。 |
| **只改正文，保留引文** | 修改写入新副本，保留已有引文域、书目、书签和附件，不覆盖原稿。 |

## 用法示例

脚本需要 Python 3.10 或更新版本；真实题录和插件刷新需自行安装 NoteExpress。连接目标库需要可用的本机接口；在 Word 或 WPS 刷新需 Windows 和相应的 NoteExpress 加载项。

**把旧稿里的 `[1]` 转为动态引文。** 打开对应的 NoteExpress 库，在此 Skill 的目录运行。原稿应有对应的编号书目。

```powershell
python scripts/edit_ne_citations.py prepare 原稿.docx --out plan.json
python scripts/match_references.py plan.json --out refs.json

# 核对计划中的引文位置与题录匹配结果后，再生成副本
python scripts/edit_ne_citations.py apply 原稿.docx --plan plan.json --refs refs.json --out 已转引文.docx
```

指引：[SKILL.md](SKILL.md) · [题录匹配、旧稿编辑与书目刷新](reference/citation-operations.md)

## 离线试跑

下面使用随包提供的合成题录。可以生成文档并核对动态域结构，不连接文献库，也不启动 Office。

```powershell
python scripts/build_ne_docx.py --review scripts/example_review.md --refs scripts/example_refs.json --out example.docx
python scripts/verify_ne_docx.py example.docx --expect-fields 4
```

合成题录与真实库无关，不用于插件回库刷新。

## 版本与验证

[1.1 条目排版](reference/citation-operations.md#bibliography-layout)可单独调整参考文献条目的中西文字体、字号、行距和悬挂缩进，不改标题。1.1 原版通过 Word 和 WPS 的合成稿保存回读。本候选重新执行的是离线验证，不包含 Office 实测或 NoteExpress 插件刷新。需刷新时先刷新再排版。

## 许可

本 Skill 使用 [MIT 许可证](LICENSE)。
