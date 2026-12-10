# NoteExpress 引文在 DOCX 中的形式

本页描述这个 Skill 生成和检查的兼容结构，不是 NoteExpress 的官方格式规范。示例中的标识均为合成值，可用[纯离线样例](../README.md#离线试跑)和自动测试复现。

## 引文域、题录和文献库

- 一个引用位置对应一个 Word 复杂域，域指令形如 ` ADDIN NE.Ref.{域 GUID}<Citation>…</Citation>`。前导空格、域类型和带花括号的 GUID 属于指令的一部分。
- **域 GUID** 标识文档中的引用位置；**题录 UID** 标识这条文献；**DBUID** 标识文献库。不要用整数题录 ID 或显示编号代替 UID。给真实稿件写引文时，先从目标库核对 UID 和 DBUID。
- `word/document.xml` 用 `fldChar` 的 `begin / separate / end` 分隔指令和显示结果。脚本写非空的临时显示，例如 `[?]` 或按首次出现顺序计算的编号。正式编号和书目由安装的 NoteExpress 加载项刷新。

## 多条文献共用一个引文

这个 Skill 为每条文献生成一个 `Group`，其中有一个 `References/Item`。一个引文域可包含多个这样的组；不要把多条文献塞进同一个 `Group`。

```xml
<Citation>
  <Group><References><Item>…第一条的字段…</Item></References></Group>
  <Group><References><Item>…第二条的字段…</Item></References></Group>
</Citation>
```

为便于阅读，示例分了行；生成脚本会将写入域的指令保持为单行。校验器检查每个 `Item` 下列字段的顺序：

| 顺序 | 字段 |
| :--- | :--- |
| 1–4 | `ID`、`UID`、`Title`、`Template` |
| 5–8 | `Star`、`Tag`、`Author`、`Year` |
| 9–10 | `Details`、`Extra` |

题录元数据在 `Details`。已知的库 DBUID 和特定引用的页码分别写入 `Extra/DBUID`、`Extra/CitPages`。簇的前缀和后缀由编辑器分别放在首组和末组。实际输入字段参见[题录映射](mcp-mapping.md)。

## 检查与保存

脚本既能读域指令中内联的 `Citation`，也能从 `word/settings.xml` 中形如 `NE.Ref{域 GUID}` 的文档变量读取题录数据。不要因显示文本不同或内联 XML 不可见就覆盖这些变量。已有 `NE.Bib` 书目域时，使用[刷新步骤](citation-operations.md#refresh)，不要再手工插入第二份。

```powershell
python scripts/build_ne_docx.py --selftest
python scripts/verify_ne_docx.py 示例.docx --expect-fields 4
```

结构检查不能证明引用支持论断，也不能代替 Word/WPS 的保存回读或插件刷新测试。合成题录仅用于离线验证，不应在真实 NoteExpress 库中尝试刷新。
