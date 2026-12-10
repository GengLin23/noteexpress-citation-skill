# NE MCP 返回 → refs.json 映射

## 1. 建议的 MCP 调用顺序

工具名以当前会话实际暴露的为准；下面是本项目的约定：

```text
noteexpress_list_refs(category_id=..., page=1, page_size=...)  # 分页取题录摘要
noteexpress_get_ref(uid="{题录UID}", main_fields_only=false)                     # 取完整题录
noteexpress_search_refs(title=..., author=..., year=...) # 按需检索
noteexpress_get_note(...)                                # 仅在需要理解内容时
noteexpress_list_attaches(uid=...)                       # 仅在需要附件清单时
```

批量抓取时直接使用 `ne-review/refs.raw.json`。**不要只凭 `list_refs` 的摘要生成引文**，摘要通常缺
`Template`/`Details`，NE 格式化会缺字段。

## 2. 三个 ID 不要混

| 概念 | 在 NE 域数据里的位置 | 说明 |
|------|----------------------|------|
| 题录 UID | `<Item><UID>` | GUID，38 字符；引用的唯一依据 |
| 题录整数 ID | `<Item><ID>` | 库内编号；可缺省，缺省用 0 |
| 题录库 DBUID | `<Item><Extra><DBUID>` | 库 GUID；后续「更新题录」用 |
| 引文域 GUID | `NE.Ref.{…}` | 每个引用簇新生成，脚本自动产生 |

`list_refs` 里的“编号”如果是整数，**不能**直接当 UID 用。让 MCP 返回 UID，
或调用 `get_ref` 拿 UID。

## 2.5 `noteexpress_get_ref` 的结构示例

下面是合成数据；服务名、字段数量和别名以实际连接为准。

```json
{
  "uid": "00000000-0000-4000-8000-000000000004",
  "id": 1,
  "template": "Journal Article",
  "fields": {
    "Title": "…", "Author": "Example, A; Fixture, B", "Year": 2024,
    "Journal": "Journal of Example Studies", "Volume": 12,
    "Pages": "1-10", "DOI": "10.0000/example.fixture.04",
    "URL": "https://example.invalid/refs/01", "Language": "en",
    "ISSN": "0000-0000", "Reference": "Journal Article",
    "Impact": "0.000", "Collection": "Example", "Abstract": "…",
    "Keywords": "…", "Database": "ExampleDB", "Date": "…", "Tags": "…",
    "Star": "no", "Read": "yes", "Priority": "(none)"
  },
  "notes": [], "folders": [{"id": -3, "title": "References"}], "attachments": []
}
```

要点：

- 题名/作者/年份/期刊名在 **`fields{}`** 里，键是模板的**显示名**（英文库是 `Title`/
  `Author`/`Journal`，中文库可能是 `题名`/`作者`/`刊名`），不是 `_journal` 这种内部名。
- 在题录结果中取不到 DBUID 时，库 UID 可由 `noteexpress_get_server_status` 的
  `current_library.library_id`（无花括号），传给 `--dbuid`。
- `fields{}` 里的 `Impact`/`Collection`/`Abstract`/`Database`/`Star`/`Read`/`Date`/
  `Tags` 不是 NE Details 字段，写进 `<Details>` 只会变成无意义节点。
- 脚本（本仓库版本）已处理以上情况：`fields{}` 显示名会回填 `Title`/`Author`/`Year`，
  其余按 `DETAIL_ALIASES` 映射或丢弃。取不到完整字段时，请补取题录，而不是猜填。

## 2.6 推荐的实际取值顺序

```text
noteexpress_get_server_status            → library_id（当 --dbuid）
noteexpress_list_categories              → 目标文件夹 category_id
noteexpress_list_refs(category_id, page_size=500, summary_mode=true)  → uid 清单
noteexpress_get_ref(uid, main_fields_only=false)                      → fields{} 全字段
```

`summary_mode=true` 的返回已含 `uid`/`id`/`title`/`author`/`year`/`_doi`，可直接
喂给脚本；`main_fields_only=false` 才能拿到 `Pages`/`Volume`/`ISSN` 等全套字段。


## 3. 归一化 JSON

```json
{
  "references": {
    "{UID}": {
      "id": 2,
      "uid": "{UID}",
      "dbuid": "{库DBUID}",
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
        "DBUID": "{库DBUID}"
      }
    }
  }
}
```

脚本也接受：

- 顶层直接是 `{UID: {...}}`；
- 顶层是题录数组；
- 顶层是 MCP 常见包装 `{"data": ...}` / `{"result": ...}` / `{"items": [...]}`；
- 单条题录对象（含 `uid`）；
- 每条题录直接给 `"raw_item_xml": "<Item>…</Item>"`（NE 自己导出的 XML）。

## 4. 字段别名

脚本对以下键名做了兼容（大小写不敏感）：

| 目标 | 可接受的键 |
|------|------------|
| uid | `uid` `UID` `refUid` `referenceUid` `uuid` `guid` `题录UID` |
| id | `id` `ID` `refId` `referenceId` `recordId` `编号` |
| dbuid | `dbuid` `DBUID` `db_uid` `databaseUid` `libraryUid` `库UID` |
| title | `title` `Title` `题名` `标题` |
| template | `template` `type` `refType` `referenceType` `itemType` `文献类型` `类型` |
| author | `author` `authors` `Author` `作者`（字符串或数组） |
| year | `year` `Year` `年份` `date` `出版年`（会从日期里取 4 位年份） |
| details | `details` `fields` `metadata` `字段`，也接受顶层 `journal` `volume` `issue` `pages` `publisher` `doi` `url` `language` 等 |
| extra | `extra` `Extra` `dbuid` `CitPages` `CitPrefix` `CitSuffix` |

作者数组支持：

```json
"authors": [
  {"lastName": "Vaswani", "firstName": "A"},
  {"name": "Shazeer, N"}
]
```

会拼成 `Vaswani, A; Shazeer, N`。

## 5. Details 键映射

| 常见输入 | NE 字段 |
|----------|---------|
| `journal` / `期刊` / `刊名` / `publication` | `_journal` |
| `volume` / `卷` | `_volume` |
| `issue` / `number` / `期` | `_issue` |
| `pages` / `page` / `页码` | `_pages` |
| `publisher` / `出版社` / `出版者` | `_publisher` |
| `doi` / `DOI` | `_doi` |
| `url` / `链接` | `_url` |
| `language` / `语言` | `_language` |
| `editor` / `编者` | `_editor` |
| `isbn` / `issn` / `edition` / `版次` | 同名下划线字段 |
| `address` / `出版地` | `_address` |

中文语言值会归一：`chi` / `中文` / `zh` → `Chinese`；
`eng` / `英文` / `en` → `English`。

## 6. Template 映射

脚本会把常见中文类型映射到 NE 英文模板名：

| 输入 | 输出 |
|------|------|
| 期刊 / 期刊论文 / 期刊文章 / article | `Journal Article` |
| 图书 / 专著 / book | `Book` |
| 学位论文 / 毕业论文 / thesis | `Thesis` |
| 会议论文 / 会议 / conference | `Conference Paper` |
| 网页 / 网站 / webpage | `Web Page` |
| 报告 / report | `Report` |
| 报纸 / newspaper | `Newspaper Article` |
| 专利 / patent | `Patent` |

映射表不认识的值会原样保留。若该值不是 NE 已安装的模板名，格式化时该题录可能
按默认模板输出，需要让 MCP 返回准确的 `Template`。

## 7. 数据不完整时怎么办

| 情况 | 处理 |
|------|------|
| 只有 UID，没有标题/作者 | 先 `get_ref`；仍拿不到就停下来问用户，不要编造 |
| 没有 DBUID | `ne_mcp_client.py fetch` 会把 `library.id` 写进 JSON 顶层，脚本自动采用；也可以 `--dbuid` 显式补。都没有时首次格式化通常仍能显示（NE 用内嵌快照），但「更新题录」会找不到库 |
| 没有 Template | 脚本回退 `Journal Article` 并打印 WARN；正式交付前应补 |
| 返回的是整数编号 | 不能当 UID；用带 GUID 的字段 |
| 有笔记/附件 | 不要默认写进综述正文；按需读取 |
