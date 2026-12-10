# 题录匹配和旧稿引文操作

所有命令从技能根目录执行。其他工作目录可使用脚本的绝对路径。输入文档可以是 Word 或 WPS 保存的普通 `.docx`。命令中的输出文件必须尚不存在。以下步骤都不会写入 NE 文献库。

## 从书目找到题录 UID

单条或批量输入均可。文本文件每行放一条书目，支持 `[1]`、`1.` 等编号。JSON 文件适合分别提供题名、DOI、作者或年份，例如：

```json
{"references":[{"key":"li2020","title":"原始文献题名","author":"李明","year":2020}]}
```

```powershell
python scripts/match_references.py 书目.json --out 匹配.json
```

启动 NoteExpress 并打开目标库。脚本分页读取当前库的摘要，用 DOI、规范化题名和可用的作者、年份区分候选。近似题名还需要作者和年份佐证。选中的 UID 会再经 MCP 读取完整题录，库发生切换时整批退出。指定文件夹或离线匹配可加 `--refs 该范围的完整题录快照.json`，其中应有可靠的库 DBUID。

查看报告的 `library.id` 和每行的 `key/status/uid/candidates`。`matched` 可用于写域。遇到 `ambiguous` 或 `unmatched`，先看候选和原始书目，补 DOI 或更完整的题名、作者和年份再跑。无需重做已确认项时，可单独获取已核实 UID 的真实题录并在自定义计划中使用 `uids`。禁止把歧义项直接改成 matched。若文档里已无书目，单凭显示的 [1] 无法确定题录。

## 普通编号转 NE 引文

```powershell
python scripts/edit_ne_citations.py prepare 原稿.docx --out 转换计划.json
python scripts/match_references.py 转换计划.json --out 匹配.json
python scripts/edit_ne_citations.py apply 原稿.docx --plan 转换计划.json --refs 匹配.json --out 已转域.docx
```

1. `prepare` 只读取文档。在独立的“参考文献”“References”等标题后，按连续的、每段一条的编号书目建立映射，定位标题前的正文编号，支持重复引用、合引和形如 [1–3] 的区间。
2. 查看计划中的 `references`、`operations`、`notes`。按原文确认哪些标记实际是引文，排除数据、公式等普通编号。删除或修改转换位置后也要复核书目覆盖范围。计划绑定原来的正文版本，改过原稿后须重新准备。
3. 只有全部书目条目都能由正文解释时，才将原有纯文本标题及连续条目包入一个 NE 书目域。这样插件可以按样式输出一次标题；后面的附录留在域外。有未引用条目时保留原有纯文本书目，先决定如何保留或处理这些条目，再刷新，以免产生两份书目。
4. 写入与刷新是两个阶段。写域后的 `[?]` 是临时显示。要交付可读的编号和书目，继续下面的刷新步骤。

## 在旧稿中指定局部操作

```powershell
python scripts/edit_ne_citations.py list 原稿.docx
python scripts/edit_ne_citations.py apply 原稿.docx --plan 修改.json --refs 匹配.json --out 修改后.docx
```

`list` 按处列出已有 NE 引文的域 GUID、所在段落、是否支持编辑、内含题录 UID。修改计划为 `{"operations":[...]}`。下表各行是独立示例，需换成实际原文、检索键、GUID。不要在同批计划中对同一域做两次修改。

| 目标 | 单个操作 |
|---|---|
| 句后插入 | `{"action":"insert","anchor":"该句的唯一原文。","position":"after","keys":["li2020"]}` |
| 将作者年转为域 | `{"action":"convert","anchor":"(Li, 2020)","occurrence":2,"keys":["li2020"]}` |
| 替换整个引文簇的题录 | `{"action":"replace","guid":"{域GUID}","keys":["li2020"]}` |
| 在原处合引另一篇 | `{"action":"merge","guid":"{域GUID}","keys":["wang2021"]}` |
| 把已有的另一处引文移入当前簇 | `{"action":"merge","guid":"{保留的域GUID}","from_guids":["{被合入的域GUID}"]}` |
| 修改页码与前后缀 | `{"action":"properties","guid":"{域GUID}","pages":"23–25","prefix":"参见 ","suffix":""}` |
| 分别标注合引各篇页码 | `{"action":"properties","guid":"{域GUID}","pages":{"{题录UID一}":"23","{题录UID二}":"80–82"}}` |
| 移除指定引文簇 | `{"action":"delete","guid":"{域GUID}"}` |

- 普通文本通过同段原文定位，允许文字跨普通格式片段。`occurrence` 从 1 开始，只数可编辑正文中的精确匹配。省略时要求唯一。作者年合引需逐项明确题名和年份，特别留意同作者同年和 a/b；确认后再填写完整 `keys`。
- `keys` 引用匹配报告中已确认的键。已有从 NE 获取的完整题录时，也可以用 `uids` 代替 `keys`。两处已有域合并、删除或仅改页码和前后缀时无需提供 `--refs`。已有域合并保留各篇页码，并移除被合入的域；若该域含前后缀，需明确合并后的前后缀。周围标点保留原样。替换整个簇时保留簇前后缀以及仍在簇中的题录页码。删除仅作用于文档，不删除库题录。
- 编辑覆盖普通正文以及表格内的普通段落。遇到脚注、尾注、修订、内容控件、跨段引文或嵌套域，使用相应插件在副本里处理。编辑器会拒绝找不到的目标、重叠修改、受保护位置或缺题录的计划。保留书签、其他域、媒体及未涉及的文件部件。

<a id="refresh"></a>

## 在 Word 或 WPS 中刷新并保存

```powershell
python scripts/format_ne_docx.py 修改后.docx --out 交付稿.docx --engine wps --style "中华人民共和国国家标准_GBT_7714-2015"
```

需要 Windows、Python 3.10 或更新版本、运行中的 NE 和对应宿主可用的 NE 加载项。`--style` 可省略；指定时使用本机 `%APPDATA%\NoteExpress\Styles` 中的完整文件名，去掉 `.nes`。只写“GB/T 7714”无法区分版本和著录方式。

`--engine word` 只用 Microsoft Word，`--engine wps` 只用 WPS；不限宿主时 `auto` 优先 WPS，宿主失败后在全新的副本上尝试 Word。`--timeout 90` 是每个宿主的等待秒数。脚本调用 NE 的“快速格式化”，等引文与书目稳定后保存、关闭、重新打开并回读。输出 JSON 记录实际宿主、引文域数、非空书目域数、样式名及是否已重开。失败不会发布交付稿；可保留已转域的副本继续排查。不要关闭用户已打开的 Office 进程。

报告时分别说明哪些题录已匹配、哪些域已写入以及插件刷新是否成功。结构检查和保存回读不能证明每条文献支持正文中的论断，本流程未提供全文引用正确性审计。

某些 NE 设置会在文末额外生成自己的“校对报告”（`ADDIN NE.Rep`），例如列出题录缺失字段。保留插件结果并向用户说明；脚本不会修改全局设置，也不会据此判定引用正确。

<a id="bibliography-layout"></a>

## 只调整已生成的参考文献条目排版（1.1）

需要刷新书目时，先用当前宿主的 NE 加载项完成“快速格式化”并保存，再对已生成的书目副本运行。已有动态书目的旧稿可直接运行；这一步不需要启动 Office 或连接文献库。1.1 原版曾核对 Word 和 WPS（12.1.0.30321）的合成 DOCX 保存回读。清理后的候选包仅重新进行离线验证，未运行 Office 或 NoteExpress 插件刷新。

```powershell
python scripts/format_ne_bibliography.py 已刷新.docx --out 排版后.docx --font "Times New Roman" --east-asia-font "宋体" --font-size-pt 10.5 --line-spacing 1.5 --hanging-cm 1.27
```

所有排版选项可单独指定；不传的项目保持原样。

- `--font` 默认将所选字体用于各文字类型；用 `--east-asia-font` 单独覆盖东亚字体。字体应安装在打开文件的电脑，脚本不嵌入字体。`--font-size-pt` 用磅，接受 0.5 磅的倍数；粗体、斜体、颜色等不变。
- `--line-spacing 1.5` 表示 1.5 倍行距；若要求固定值，例如 18 磅，使用 `--line-spacing-pt 18`，二者不可同时使用。段前、段后设置不变。
- `--hanging-cm 1.27` 表示悬挂 1.27 厘米（0.5 英寸）。首行从正文左边界开始，后续行向内缩进指定距离，右缩进保留；设为 0 取消该悬挂并与左边界对齐。
- 默认识别唯一一个 `NE.Bib` 域中逐段排列、编号递增的条目（包含直接 Word 自动编号的条目；自动生成的编号标签仍用 Word 编号样式）。只改条目排版，不改参考文献标题、正文、附录、引文域、域代码、条目文字、NE 缓存或其他文档部件。自定义标题用 `--heading-text "原题"` 明确指定，脚本仍不会修改标题。作者年书目可使用 `--entry-mode author-date`；须有可识别的标题且每段是含年份或 n.d. 的一条书目。遇到多书目、受保护内容、同一段混排或边界不明确时，不生成文件。
- 保存重开后，可以将命令中的 `--out 排版后.docx` 替换为 `--check`，以重开的文件作输入并传入相同选项，只读检查直接格式和可确定的 Word 样式继承。无法可靠核对的主题字体、部分编号样式或文档网格会报「无法核验」，请直接在 Word 查看。该检查不代替视觉核对，也不会验证字体是否安装。
- **先刷新，再排版。** 切换 NE 样式、增删引文或重新 Quick Format 时，插件可能重建书目并覆盖这次直接排版；用相同选项对新刷新副本再执行一次。此功能不修改全局 `.nes` 样式，也不修改“参考文献”标题。
