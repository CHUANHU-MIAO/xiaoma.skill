# Word 工程化交付规范

## 一、版式基线（政府投资项目报送稿）

| 元素 | 规格 |
|---|---|
| 纸张 | A4（210×297mm），纵向；附表可横向 |
| 页边距 | 上 2.54 / 下 2.54 / 左 3.17 / 右 2.54 cm（或按模板） |
| 正文 | 宋体 小四（12pt）或 四号（14pt），首行缩进 2 字符，行距固定 22~28 磅 |
| 一级标题 | 黑体 三号，居中或左对齐，另起页，段前段后 12 磅 |
| 二级标题 | 黑体 四号 |
| 三级标题 | 黑体 小四 |
| 表格文字 | 宋体 五号（10.5pt）或 小五（9pt），首行**不缩进** |
| 表题 | 表 X-X 名称，置于表上方，居中，黑体小四 |
| 图题 | 图 X-X 名称，置于图下方，居中 |
| 页码 | 页脚居中，"第 X 页 共 Y 页"或纯数字 |

## 二、python-docx 操作要点

### 2.1 改文档：就地改 run，不要重建段落

```python
from docx import Document

doc = Document(path)

def replace_in_paragraph(p, old, new):
    """保留 run 起始格式：把命中文本落在首个 run 上，其余 run 清空。"""
    if old not in p.text:
        return 0
    hit = 0
    full = "".join(r.text for r in p.runs)
    if old not in full:
        return 0
    # 简单可靠做法：重建 run 文本序列
    new_full = full.replace(old, new)
    hit = full.count(old)
    # 保留第一个 run 的格式，把全文放到它上面
    if p.runs:
        p.runs[0].text = new_full
        for r in p.runs[1:]:
            r.text = ""
    return hit
```

> 注意：这样会丢失段内局部加粗/斜体。若原文有局部格式，改用"定位 run 边界 + 只替换落在同一 run 内的片段"的方式，或按 run 分段拼接替换。

### 2.2 新建文档：从模板复制再清空正文

比从空白文档新建更安全，样式、页面设置、页眉页脚全部继承：

```python
import shutil
from docx import Document

shutil.copy(template, target)
doc = Document(target)
body = doc.element.body
for child in list(body):
    if child.tag.endswith('}sectPr'):
        continue
    body.remove(child)
# 之后往 body 里追加段落/表格，最后保留 sectPr
```

### 2.3 表格规范

```python
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

table = doc.add_table(rows=1, cols=n)
table.style = 'Table Grid'
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = True

# 表头跨页重复 + 行不跨页断开
def fix_table_layout(table):
    tr = table.rows[0]._tr
    trPr = tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    tblHeader.set(qn('w:val'), "true")
    trPr.append(tblHeader)
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement('w:cantSplit')
        cantSplit.set(qn('w:val'), "true")
        trPr.append(cantSplit)

# 单元格首行不缩进
def clear_indent(cell):
    for p in cell.paragraphs:
        p.paragraph_format.first_line_indent = 0
        p.paragraph_format.space_before = 0
        p.paragraph_format.space_after = 0
```

- 列宽手工分配，避免"数字折行成两行"；
- 表格宽度 = 版心宽度（A4 纵向约 15.9cm，横向约 24.7cm）；
- 长表跨页时，表头必须重复，且不允许一行被拆到两页。

### 2.4 目录（TOC 域）

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_toc(paragraph):
    run = paragraph.add_run()
    fldChar = OxmlElement('w:fldChar'); fldChar.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve')
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    fldChar2 = OxmlElement('w:fldChar'); fldChar2.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = "右键更新域生成目录"
    fldChar3 = OxmlElement('w:fldChar'); fldChar3.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar); run._r.append(instr)
    run._r.append(fldChar2); run._r.append(t); run._r.append(fldChar3)

# 让 Word 打开时自动更新域
settings = doc.settings.element
update = OxmlElement('w:updateFields'); update.set(qn('w:val'), 'true')
settings.append(update)
```

**目录必须靠标题样式生成**，不能手打。标题用 `doc.add_paragraph(text, style='Heading 1')`，不能手动设字号冒充。

如果 TOC 位于 `sdt` 内容控件内，替换条目时必须限定在 `w:sdtContent` 边界内操作，否则会破坏控件结构。

### 2.5 分节与横向附表

```python
from docx.enum.section import WD_ORIENT, WD_SECTION

new_section = doc.add_section(WD_SECTION.NEW_PAGE)
new_section.orientation = WD_ORIENT.LANDSCAPE
new_section.page_width, new_section.page_height = \
    new_section.page_height, new_section.page_width
new_section.footer.is_linked_to_previous = False   # 页码分节重编
```

封面、扉页、目录、正文、附表各自分节；正文页码从 1 起，前置部分可用罗马数字或不编页码。

### 2.6 书签与目录配对

- 每插入/删除一个标题，要检查 `bookmarkStart` / `bookmarkEnd` 是否成对；
- 删段落时若只删了 `bookmarkStart` 所在段，会留下孤儿书签，导致 Word 报错或目录点击失效；
- 删除后用全量配对法校验：收集所有 `bookmarkStart` 的 id，与 `bookmarkEnd` 的 id 做集合比较。

```python
from docx.oxml.ns import qn
starts, ends = [], []
for el in doc.element.body.iter():
    if el.tag == qn('w:bookmarkStart'): starts.append(el.get(qn('w:id')))
    if el.tag == qn('w:bookmarkEnd'):   ends.append(el.get(qn('w:id')))
print("孤儿:", set(starts) ^ set(ends))
```

## 三、生成流程（推荐）

```
1. 复制模板 → 清空正文（保留 sectPr）        build/step1_init.py
2. 按章写内容，每章一个函数                    build/step2_ch1.py …
3. 插入表格，统一套 fix_table_layout()
4. 插入目录域 + updateFields
5. 保存 → audit_docx.py 审计
6. LibreOffice 转 PDF → 目视抽查关键页
7. 交付
```

分脚本写而不是一个大脚本，好处是改一章只重跑一章，出错可回退。

## 四、转换与渲染校验

```bash
# 有 LibreOffice 时
soffice --headless --convert-to pdf --outdir _build "报告.docx"
```

PDF 出来后必须目视检查：

1. 封面是否完整、有无空白页；
2. 目录页码是否与正文一致（不一致就让用户在 Word 里 Ctrl+A → F9）；
3. 大表是否跨页断行、表头是否重复；
4. 是否有孤行（一页只有一两行正文）；
5. 最后一页是否正常。

没有 LibreOffice 时，用 `inspect_docx.py` 统计段落/表格数，并在交付说明中写明"未做渲染校验，页数以 Word 打开为准"。

## 五、文件管理

```
项目目录/
├── 报告名.docx                    ← 交付件
├── _build/
│   ├── facts.md                   ← 项目事实台账
│   ├── decisions.md               ← 用户否决过的写法
│   ├── step1_init.py …
│   └── backup/
│       ├── 用户改前_20261120.docx
│       └── 本轮改前_20261125.docx
└── 附表.xls
```

- 命名：`YYYYMMDD-HHMM-项目名.docx`，重大改版追加 `(2)(3)`；
- **覆盖前必备份**，备份文件名带时间；
- 用户说"我自己留了副本，直接在原稿上改"时才覆盖；
- 不要在交付目录堆砌中间脚本，统一放 `_build/`。

## 六、格式检查清单

- [ ] 封面：项目名称、编制单位、编制日期、资质章位置
- [ ] 扉页：编制人员（项目负责人/审核/审定）、资质证书编号
- [ ] 目录：三级标题齐全，页码与正文一致
- [ ] 正文字体字号统一，无半角标点混入
- [ ] 所有表格有表号表名，宽度不超版心，首行不缩进
- [ ] 所有图片有图号图名，清晰度足够（≥150dpi）
- [ ] 页码连续，附表节横向
- [ ] 页眉（如有）与章名对应
- [ ] 文档属性：标题、作者、单位
