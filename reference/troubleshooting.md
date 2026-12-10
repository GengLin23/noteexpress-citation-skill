# 排查：域不识别 / 格式化失败

先确认三件事：

1. `.docx` 里的引文是**域**，不是纯文本（Word 里按 `Alt+F9` 能看到
   ` ADDIN NE.Ref.{…}`）。
2. 域代码以 ` ADDIN NE.Ref.` 开头。`<Citation>` 数据可能内联在域代码中，也可能存于 `NE.Ref{GUID}` 文档变量。
3. NoteExpress 桌面端在运行，并且当前库与 `DBUID`/题录 UID 对得上。

## 现象 → 原因 → 处理

### 格式化后仍是 `[?]`

- NE 没有真正执行格式化：让用户在 NE 工具栏点「格式化参考文献 / Quick Format」，
  不是在 Word 里按 F9。
- 文档里没有域（只有文本）：检查 Markdown 是否使用了 `[[cite:…]]`，脚本输出的
  `fields` 数量是否为 0。
- 域代码前缀被改成了 ` COMMENTS …`：重新用脚本生成，不要手工改 `Code.Text`。
- 域结果为空导致 NE 当坏域处理：脚本必须写非空占位 `[?]`。

### NE 提示「引文无参考文献数据」/ 找不到题录

- `Item` 子节点少于 10 个，或顺序不对：按
  [ne-field-format.md](ne-field-format.md) 的
  10 个位置补齐（`Details`、`Extra` 可以是空节点）。
- `UID` 不是 38 字符带花括号 GUID，或与 `.{域GUID}` 混用。
- `DBUID` 不是当前库的 GUID：把 MCP 返回的库 UID 写进
  `<Extra><DBUID>`，或用 `--dbuid` 统一补。
- 题录已被删除：MCP 重新取一条，不要用旧 UID。

### 文末没有参考文献表

- 没有执行格式化，或样式设置失败：先确认 NE 能正常格式化一条手工插入的引文。
- 样式名写错：生成时 `--style-name`、刷新时 `--style` 都应填写 `%APPDATA%\NoteExpress\Styles` 下真实存在的
  `.nes` 文件名（去掉扩展名），例如 `中华人民共和国国家标准_GBT_7714-2015`、
  `Chinese Std GBT7714(numeric)`。写 `GBT7714` 这种缩写 NE 不报错，只会静默沿用
  当前样式，于是“格式化了但样子不对”。先 `dir /b "%APPDATA%\NoteExpress\Styles\*.nes"`。
- 样式里引文/参考文献配置异常：换一个内置样式（如 `Author-Date`）再试。
- 新稿由 NE 生成书目。转换旧稿时，编辑器可将已有的编号书目包入一个 NE 书目域，保留后续附录。已有动态书目时不要重复插入。

### 编号从 1 重新开始 / 已有正文编号不动

这说明正文里的旧引文是**纯文本**，NE 不认识它们。只能用 NE 域替换：
本 skill 生成的文档中，正文引文都应来自 `[[cite:…]]` 占位符。

### 域数量不对

- 一个引用簇 = 一个域；`[[cite:A,B]]` 只产生 1 个域，不是 2 个。
- 同一处想输出两条独立引文（各自编号）时，写成两个占位符，中间用标点分隔。
- 脚本打印的 `fields` 数量就是应看到的域数量。

### 同一处两条引文只显示一条编号（如 [8,22] 变成 [22]）

按这个顺序查，**先查 Group**：

1. `Alt+F9` 看域代码里的 `<Group>` 个数。期望「几条题录就几个 Group、每组一个 Item」。
2. **一个域、多个 `<Item>` 挤在同一个 `<Group>` 里** → 数据写错了，NE 把该 Group
   当成一条文献：正文只输出一个编号，文末该编号下把两条题录粘连排在一起，
   而「编辑引文」还能列出两条。用 `verify_ne_docx.py` 会直接报
   `field N has one <Item> per <Group> (got [2])`。重新生成即可（脚本已改为一条一个 Group）。
3. **两个域紧挨着**（中间没有字符）→ 写法问题：两条引文各成一个域，被 NE 的相邻引文
   合并并成一个，显示也可能只留最后一条。正确写法是一个簇 `[[cite:A,B]]`。
4. **一个域、每 Group 一个 Item，显示仍只有一个编号** → 这才是 NE 侧：再点一次
   「格式化参考文献」，或检查相邻引文合并设置。

用[合引小样](../templates/cluster_probe.md)离线生成并核对各域结构；验证实际插件刷新时，需要改用自己库中真实的题录。

### 删除引文后留下空行

域代码里有 CR/LF。脚本已压缩 XML；如果用户手工编辑过域代码，重新生成。
不要手工向域指令的 XML 加入换行。

### Word 打开提示文档损坏 / 需要修复

- 不要手工改生成后的 `word/document.xml` 或 `settings.xml`。
- 用脚本重新生成；若仍损坏，把 `--style-name` 去掉（不写 `settings.xml`）再试。
- 先用 `verify_ne_docx.py` 检查生成文件，再在实际宿主打开新副本；不同 Office 版本及插件配置可能不同。

### 脚注 / 尾注里的引文不生效

本脚本只处理正文 story。脚注/尾注引文需要 Word 脚注部件和 NE 的脚注写入链路，
暂不支持；请用 NE 工具栏手工插入脚注引文。

### 用户想改引文内容

使用[旧稿操作指南](citation-operations.md)给指定域更换题录、合引、增删、改页码或前后缀。只改正文时用技能入口的保护流程。换样式或重排编号时调用格式化入口。

## Word 或 WPS 格式化失败

`format_ne_docx.py` 在临时副本上调用本机插件刷新，等待引文与书目结果稳定，然后保存并重开。只出现正文编号不能证明完成刷新。

- **打不开宿主或无独立实例。** 确认所选 Word/WPS 可正常启动并且 NE 工具栏可用。用户未限定宿主时可以用 `--engine auto`。
- **卡在快速格式化。** 核对当前库、题录 UID 和指定样式是否存在，并查看 NE 或宿主是否有等待处理的对话框。如需手动诊断，打开新副本点 NE 工具栏的“快速格式化”。不要用 Word 的 F9 代替，不要按进程名批量关闭用户的 Office。
- **等待超时或保存重开不一致。** 本次不发布输出。保留输入文件，按错误信息检查宿主、权限和样式；大稿可适当增大 `--timeout`。
- **Word 工具栏缺失。** 在 Word 的模板加载项中查看本机对应版本的 NE 模板。NE 的 `.dotm` 可能不在 `COMAddIns` 列表中。
- **格式化后域代码中没有题录 XML。** NE 可能将数据转存为 `word/settings.xml` 中的 `NE.Ref{GUID}` 文档变量。用 `edit_ne_citations.py list` 查看可解析的 UID。新稿也可用 `verify_ne_docx.py` 检查结构。题录缺年份、作者时，先判断是否是库中缺项。

## 快速自检命令

```cmd
python <skill>\scripts\build_ne_docx.py --selftest
```

用 Word 检查域（VBA 立即窗口）：

```vb
Debug.Print ActiveDocument.Fields.Count
Debug.Print ActiveDocument.Fields(1).Code.Text
Debug.Print ActiveDocument.Fields(1).Result.Text
```

期望：`Fields.Count` 等于引用簇数量；`Code.Text` 以 ` ADDIN NE.Ref.` 开头；
`Result.Text` 非空（格式化前是 `[?]`）。
