# 新建带 NoteExpress 引文的 DOCX

脚本、模板路径从技能根目录解析。将命令里的 `<skill>` 替换为实际技能根目录。

本 skill 的产物是 **真正带 ` ADDIN NE.Ref.{域GUID}<Citation>…</Citation>` 域代码的
`.docx`**。域结果只是缓存文本：编号、作者年、文末书目都由 NE 在
「格式化参考文献 / Quick Format」时计算。交付时默认加 `--display numbers`（脚本里
`--display` 的默认值仍是 `placeholder`）把顺序编号
写进域结果，草稿打开就是 `[1]`、`[8,22]` 的样子；只有当目标是著者-出版年样式、或
用户明确要求“别看编号”时才退回 `--placeholder [?]`。之后所有引文都能继续用 NE
编辑、增删、换样式。

## 新建引文草稿的前置检查

1. 确认当前会话已挂载 `ne-mcp` 工具；可用工具至少包括：
   - `noteexpress_list_refs`（按文件夹分页列出题录）
   - `noteexpress_search_refs`（按标题/作者/DOI/年份/标签/关键词搜索）
   - `noteexpress_get_ref`（按题录 UID 取完整信息）
   - `noteexpress_get_note`、`noteexpress_list_attaches`（按需，不要默认把笔记塞进综述）
2. **不要猜 MCP 参数名**。不同版本字段可能不同；先按工具描述调用一次，确认返回结构。
3. 为 `build_ne_docx.py` 选择尚不存在的输出路径。已有论文的文字修改见 [旧稿保护](../SKILL.md)。
4. 生成器写入动态域和临时显示。要得到正式编号、著者年和文末书目，按第 5 步在副本上调用 NE 加载项。

如果缺少 `get_ref` 或它不返回题录完整信息（标题/作者/年份/类型），先告诉用户
「当前 MCP 只能拿到摘要级数据，生成的参考文献可能不完整」，不要凭空补造题录。

---

## 端到端流程

### 第 1 步：确定文件夹并读取题录

1. 已提供 DOI、题名或书目时，先按 [题录核对](../SKILL.md) 检索。按目录选文献时先确定目标范围。
2. 若使用文件夹，对该文件夹分页调用 `noteexpress_list_refs`，拿到候选题录的 **UID**。
3. 对每一条**准备引用**的题录调用 `noteexpress_get_ref`（参数：题录 UID），
   保存完整返回。**只引用这里真实返回的 UID，禁止编造 UID，禁止用整数 ID 代替 UID。**
4. 把原始返回写入 `ne-review\refs.raw.json`（原样保存，便于排查）。
5. 不需要引用全部题录；按综述主题筛选。可以读取 `noteexpress_get_note` 帮助理解，
   但**不要把笔记原文直接抄进综述**。

### 第 1 步补充：要引 10 条以上时，用脚本批量取

逐条复制 `get_ref` 的返回既慢，又会悄悄抄错字段（抄错一个作者就等于编造元数据）。
`scripts/ne_mcp_client.py` 用同一个 ne-mcp 端点（streamable HTTP，纯标准库）把
「列题录 → 取全字段 → 落盘 → 生成摘要清单」一次做完：

```cmd
python <skill>/scripts/ne_mcp_client.py status
python <skill>/scripts/ne_mcp_client.py list --category 499 --page-size 500
python <skill>/scripts/ne_mcp_client.py fetch --uids uids.txt --out ne-review/refs.raw.json --digest ne-review/digest.txt
```

- `--uids` 是一行一个 UID 的文本文件（`#` 后为注释），UID 来自 `noteexpress_list_refs`；
- `fetch` 内部调 `noteexpress_get_ref(main_fields_only=false)`，`refs.raw.json` 保留原始返回
  （`{"items": [...]}`，附 `library` / `failed`），它本身就是第 3 步要的 `refs.json`；
- `digest.txt` 只有题名/作者/年/来源/DOI/摘要（默认 900 字）：**正文只依据摘要清单写**。
  这样 25~50 条题录的完整 JSON 不进上下文，也不会因为只看到标题就臆断观点；
- 有 UID 取失败时脚本退出码为 1 并列出 `failed`，要在综述里绕开或补取，不能默认它们存在；
- 端点可用 `NE_MCP_URL` 覆盖。MCP 没起来就报错退出，不要换成联网检索或别的库。

### 第 2 步：写综述正文（Markdown）

写入 `ne-review\review.md`。正文中的每一处引用使用占位符：

```markdown
# 综述标题

## 一、研究背景

以下占位符使用合成 UID。已有研究指出……[[cite:{00000000-0000-4000-8000-000000000001}]]。
同一处的多条引用放在一个簇里……[[cite:{00000000-0000-4000-8000-000000000001},{00000000-0000-4000-8000-000000000002}|prefix=参见 ]]。

需要标注页码时……[[cite:{00000000-0000-4000-8000-000000000002}|pages=12-13]]。
```

规则：

- `pages=` 只允许单条题录的簇；多条题录的簇不要写 pages。
- `prefix=` / `suffix=` 是**这一个引用簇**前后的文字（如「参见 」），不是每条题录的前后缀。
  `prefix=` 值末尾的空格会保留（`|prefix=参见 ` 输出「参见 [8]」），别再手工补空格。
- **同一处的多条引文必须写成一个 `[[cite:A,B]]`**，不要写成两个相邻占位符
  `[[cite:A]][[cite:B]]`。相邻的两个 NE 域最可能被 NE 的相邻引文合并并成一个域，
  表现为只显示一条编号、而「编辑引文」里仍有两条。真遇到这种显示时，用
  `templates/cluster_probe.md` 生成小样格式化一次来定位（判断方法见
  references/cluster-and-display.md）。
- 同一处论证尽量用 **1 个引用簇**（多条题录用逗号分隔），不要连写多个独立域；
  这样 NE 才能正确输出 `[1-3]` / `(Smith 2020; Jones 2021)` 这类簇格式。
- **不要手写 `[1]`、`(Smith, 2020)` 之类的可见编号**；显示文本由 NE 计算。
  （例外：`--display numbers` 让脚本把顺序编号写进**域结果**，域代码仍是 NE 域，
  NE 格式化时会重算覆盖；这不是"手写编号"。）
- 不要写「参考文献」列表本身；NE 格式化时会生成/更新文末参考文献域。
- 引文只出现在正文段落；本脚本暂不支持脚注/尾注中的引文。
- **先看清 `Author` 是什么再归因**：中文库（CNKI 导入）的 `Author` 常常就是机构
  （如「某大学图书馆」），不是人名。正文写「该馆/该团队的研究发现」，
  不要写成「张三认为」，也不要据此补一个人名上去。

### 第 3 步：核对 `ne-review\refs.raw.json`

`--refs` 需要一份脚本能读的题录 JSON；最省事的就是第 1 步的 `refs.raw.json`，
**不需要转换**。只有 MCP 只给了摘要、或要补 `dbuid`/`pages` 时才手工整理；最小结构如下：

```json
{
  "references": {
    "{题录UID}": {
      "id": 311,
      "uid": "{题录UID}",
      "dbuid": "{题录库DBUID}",
      "title": "题名",
      "template": "Journal Article",
      "author": "示例甲; 示例乙",
      "year": 2011,
      "details": {
        "_journal": "期刊名",
        "_volume": "10",
        "_issue": "2",
        "_pages": "100-110",
        "_language": "Chinese",
        "_publisher": "出版社",
        "_doi": "10.xxxx/xxxx",
        "_url": "https://example.invalid/refs/02"
      },
      "extra": {
        "DBUID": "{题录库DBUID}"
      }
    }
  }
}
```

字段映射与兼容别名见 [reference/mcp-mapping.md](mcp-mapping.md)；
也可直接保存 `get_ref` 原始返回，脚本会尝试识别常见字段名（`uid`、`refUid`、
`title`、`type`、`authors`、`journal`、`卷/期/页码` 等）。

`get_ref` 的返回结构可能因服务版本而异。本 Skill 支持带 `fields{}` 的模板字段
（如 `Title`、`Author`、`Year` 或 `DOI`）。若结果未包含 DBUID，请从当前库状态确认。
所以最省事的做法是直接把 `get_ref` 的 JSON 原样塞进 `refs.json`（顶层数组、
`{"data": …}` 包装都行），再用 `noteexpress_get_server_status` 的
`current_library.library_id` 传 `--dbuid`；不要手工把 `fields{}` 改写成 `details{}`。

如果 MCP 直接返回 NE 的题录 XML，可放 `"raw_item_xml": "<Item>…</Item>"` 原样使用。

`details` 的键名必须是 NE 内部字段名（`_journal`、`_volume`、`_issue`、`_pages`、
`_language`、`_publisher`、`_doi`、`_url` 等）。`template` 必须是 NE 的题录类型名
（`Journal Article` / `Book` / `Conference Paper` / `Thesis` / `Web Page` …）。
不确定时保留 MCP 返回的类型字符串，脚本会做常见中文/英文映射。

### 第 4 步：生成 docx

在仓库根目录执行（路径按实际工作目录调整）：

```cmd
python <skill>\scripts\build_ne_docx.py --selftest
python <skill>\scripts\build_ne_docx.py ^
  --review ne-review\review.md ^
  --refs ne-review\refs.raw.json ^
  --out ne-review\review.docx ^
  --style-name "中华人民共和国国家标准_GBT_7714-2015"
```

- `--style-name` 可选，但**必须填本机 NoteExpress 里真实存在的样式名**（即
  `%APPDATA%\NoteExpress\Styles\*.nes` 的文件名去掉 `.nes`），不能写 `GBT7714`
  这类缩写。写错不会报错，NE 会静默沿用当前样式，格式化结果和预期不一致。先查一次：

  ```cmd
  dir /b "%APPDATA%\NoteExpress\Styles\*.nes"
  ```

  常见名：`中华人民共和国国家标准_GBT_7714-2015`、
  `中华人民共和国国家标准_GBT_7714-2025`、`Chinese Std GBT7714(numeric)`。
  它只是把 `ne_stylename` 写进文档变量；最终样式仍以 NE 格式化时选择的为准。
- `--display` 决定**域结果**里先显示什么：`placeholder`（默认，写 `[?]`）或
  `numbers`（按首次出现顺序写编号，如 `[1]`、`[8,22]`）。`numbers` 只适用于
  顺序编码制（GB/T 7714、Vancouver 之类）；著者-出版年样式别用。两种模式下域代码
  完全一样，NE 格式化时会重算并覆盖显示文本。
- 不要手工把 `--placeholder` 改成 `[1]` 之类的**文本**：那是纯文本编号，NE 不认识；
  要"看起来正常"就用 `--display numbers`，它写的是域结果。
- `--refs` 可以直接指向第 1 步的 `refs.raw.json`：脚本认得 `{"items": [...]}`、
  `{"data": …}`、顶层数组和单条题录对象，不必再手工拼一份。
- `--dbuid`：`get_ref` 不返回库 UID。脚本会先看你传入的值，其次读 refs JSON 顶层的
  `library.id`（`ne_mcp_client.py fetch` 会写，取的是
  `noteexpress_get_server_status` 的 `current_library.library_id`），都没有才留空。
  留空的域首次格式化仍能显示（NE 用内嵌快照），但后续「更新题录」会找不到库。
  换库后一定不要沿用旧 DBUID。显式覆盖：`fetch --dbuid …` 或生成时 `--dbuid …`。
- 生成后脚本会打印域数量；`fields` 为 0 说明 Markdown 里没有 `[[cite:…]]`。

<a id="word-format"></a>

### 第 5 步　用 Word 或 WPS 刷新副本

保持 NoteExpress 桌面端运行并打开对应文献库。按[格式化与保存](citation-operations.md#refresh)选择宿主，在新文件上重新计算编号或著者年及文末书目。成功后工具会关闭并重开副本回读结果。保留生成稿，刷新失败时可继续处理。

```powershell
python <skill>/scripts/format_ne_docx.py ne-review/review.docx --out ne-review/review-formatted.docx --engine auto
```

格式化后有两件事不要误判：

- **域代码里看不到 `<Citation>` 了**：NE 把引用数据搬到文档变量 `NE.Ref{GUID}`，
  `Code.Text` 只剩 ` ADDIN NE.Ref.{GUID}`。verify 脚本会自动改从文档变量读数据，
  并打印 `info citation Data: N inline / M in document variables`；`ne_stylename`
  变量还能顺带证明样式确实写对了。
- **`warn … has no Year ('0')`**：库里的题录本身没有年份（多为网络首发/预印本），
  这是数据质量问题，不是域结构坏了，verify 记为 warn、不判 FAIL。要交付一份年份完整的
  参考文献表，得先在 NoteExpress 里补齐这些题录。

刷新异常时按[排查指南](troubleshooting.md)检查本机宿主与加载项。不要用 Word 的 F9 代替插件刷新。

---

## 交付

保留一份原始题录 JSON，生成时用 `--refs` 指向它。成品使用新文件名。说明引文簇数量、校验结果和插件刷新状态。仅在当前宿主明确要求且支持时使用其文献上报协议。

---

## 硬规则（写进域代码前必须遵守）

1. **域壳固定**：
   ` ADDIN NE.Ref.{域GUID}<Citation>…</Citation>`
   - 前导空格不能省；
   - `.{域GUID}` 必须是 38 字符带花括号 GUID，且**每个引文域唯一**；
   - 域 GUID 与题录 UID 是两个不同的 GUID，不要混用。
2. **Data 是 NE 题录快照 XML**，不是 JSON、不是纯 UID。`Item` 子节点
   **按位置读取，至少 10 个**：
   `ID, UID, Title, Template, Star, Tag, Author, Year, Details, Extra`。
   缺节点会使本项目的结构校验不通过。**一条题录一个 `<Group>`，一个 Group 只放一个
   `<Item>`**：N 条塞进同一个 Group 会被 NE 当成一条文献——正文只显示一个编号
   （`[22]` 而非 `[17,22]`），书目可能不能按条目显示。结构说明见
   [reference/ne-field-format.md](ne-field-format.md)。
3. **按域指令检查结构**。Word 中可用 `Alt+F9` 查看 `NE.Ref` 或 `NE.Bib` 指令；`verify_ne_docx.py` 用于检查新稿的文档结构。
   不要手改域类型、指令或域标记。
4. **域结果不能为空**。脚本写 `[?]` 或 `--display numbers` 的顺序编号；空结果会被 NE
   当成坏域走修复路径。
5. **域代码里不能有 CR/LF**。脚本会校验/压缩 XML；用户在 Word 里手工编辑域代码时
   也不要把 XML 换行。
6. **不要自己计算最终显示文本**。最终编号、著者年和书目由 NE 样式及插件刷新决定。书目刷新后的条目排版可按[1.1 说明](citation-operations.md#bibliography-layout)另行调整。（唯一例外是 `--display numbers` 写的**临时域结果**：它只是让草稿可读，
   格式化后由 NE 重算；不要拿它当"已定稿的编号"。）
7. **只引用 MCP 真实返回的题录**。没有 UID 的题录不能生成有效引文。

格式与 XML 细节见 [reference/ne-field-format.md](ne-field-format.md)；
显示语义与“少一条编号”的诊断见 [references/cluster-and-display.md](../references/cluster-and-display.md)；
排查见 [reference/troubleshooting.md](troubleshooting.md)。

---

## 交付前自检

- [ ] `python …\build_ne_docx.py --selftest` 通过
- [ ] 综述里每个 `[[cite:…]]` 的 UID 都能在 `refs.raw.json` 的 `items` 里找到（按原始题录逐处比对，verify 只查结构）
- [ ] 生成脚本打印的 `fields` 数量与综述中的引用簇数量一致
- [ ] `python <skill>/scripts/verify_ne_docx.py ne-review/review.docx --expect-dbuid {库GUID}`
      全项 PASS：域壳前缀、38 字符域 GUID 唯一、域代码无 CR-LF、每个 Item 前 10 节点顺序
      正确且 Title/Author/Year 非空、DBUID 与当前库一致
- [ ] 要求正式编号或书目时，使用格式化入口并记录实际宿主、引文域数、书目域数及保存重开结果。
- [ ] 格式化后的 NE 新稿可运行 `verify_ne_docx.py … --expect-fields N --require-bib`。遇到缺年份或作者的警告，核对是否源于原题录，标明缺项。

若 NE 或 Office 加载项不可用，保留已写域的草稿，说明尚未成功刷新。环境恢复后直接刷新该副本即可。

---

## 文件

| 文件 | 用途 |
|------|------|
| `scripts/build_ne_docx.py` | 零依赖生成带 NE 域的 .docx；支持 `--selftest` |
| `scripts/protect_citation_fields.py` | `edit` 安全替换已有论文的正文文字，`verify` 对照原稿校验受保护结构 |
| `scripts/ne_mcp_client.py` | 批量取题录：status / folders / list / fetch / call，落盘原始 JSON + 摘要清单 |
| `scripts/verify_ne_docx.py` | 交付前结构性校验：域壳、域 GUID 唯一、Item 10 节点、DBUID；`--require-bib` 用于格式化后自检 |
| `scripts/format_ne_docx.py` | 通过 Word 或 WPS 刷新、保存并重开副本；旧 PowerShell 入口仍可调用 |
| [旧稿操作指南](citation-operations.md) | 通过库 UID 匹配题录，在已有 DOCX 中增删、合引、转换引文 |
| `scripts/inspect_ne_fields.py` | 逐域打印 Group/Item 数、簇内 UID、结果文本；已格式化的稿件另核对文档变量 |
| `templates/cluster_probe.md` | 引文簇/相邻合并自测小样：六种写法，复制后换成自己的 UID |
| `references/cluster-and-display.md` | 域结果 vs 域代码、编号模型、`[8,22]`→`[22]` 的四支诊断（先数 Group）、Word 预检 |
| `scripts/example_review.md` | 占位符写法示例 |
| `scripts/example_refs.json` | `refs.json` 结构示例 |
| `reference/ne-field-format.md` | 域代码 / Data XML / 存储模式的事实 |
| `reference/mcp-mapping.md` | MCP 返回字段 → `refs.json` 的映射与别名 |
| `reference/troubleshooting.md` | 域不识别、样式名写错、Quick Format 自动化（Host COM / Quit 报错 / AddIns）排查 |
