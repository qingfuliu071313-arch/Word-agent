---
name: word-edit
description: >-
  Content editing module for academic paper Word documents. Handles text
  replacement, paragraph rewriting, section block replacement, insertion,
  deletion, and tracked changes mode. Auto-selects the most efficient tool
  path for each operation.
  Triggers: 修改内容, 改写, 替换, 把XX改成YY, change, rewrite, modify,
  replace, 添加段落, 删除段落, tracked changes, 修订模式.
allowed-tools: Read Write Edit Bash Glob Grep mcp__word-document-server__create_document mcp__word-document-server__create_custom_style mcp__word-document-server__copy_document mcp__word-document-server__add_heading mcp__word-document-server__format_text mcp__word-document-server__search_and_replace mcp__word-document-server__insert_line_or_paragraph_near_text mcp__word-document-server__replace_paragraph_block_below_header mcp__word-document-server__replace_block_between_manual_anchors mcp__word-document-server__delete_paragraph mcp__word-document-server__add_paragraph mcp__word-document-server__insert_header_near_text mcp__word-document-server__insert_numbered_list_near_text mcp__word-document-server__find_text_in_document mcp__word-document-server__get_paragraph_text_from_document mcp__word-document-server__get_document_outline mcp__word-mcp-live__edit_text mcp__word-mcp-live__insert_text mcp__word-mcp-live__delete_text mcp__word-mcp-live__replace_text mcp__word-mcp-live__get_active_document mcp__word-mcp-live__undo_last_operation mcp__word-mcp-live__insert_equation mcp__word-mcp-live__insert_cross_reference
metadata:
    version: "1.1.0"
    category: editing
    upstream-skills: [word-read]
    downstream-skills: [word-check]
---

# Word Content Editor

## Overview

Word Content Editor modifies text content in Word documents while preserving formatting. It auto-selects the most efficient editing tool for each operation. For tracked changes, it falls back to XML manipulation via the docx skill.

## When to Use

- Replacing words, phrases, or sentences in the document
- Rewriting one or more paragraphs
- Inserting new paragraphs or sections
- Deleting paragraphs
- Making changes with tracked changes (revision marks)
- Creating a new document from scratch (with template or format spec)

## When NOT to Use

- Changing fonts, spacing, or styles → use word-format
- Modifying tables or figures → use word-table-figure
- Managing references or citations → use word-reference
- Reviewing/responding to reviewer comments → use word-review

## Prerequisites

- Document Map from word-reader (recommended but not required for simple replacements)
- For tracked changes: docx skill scripts available (`unpack.py`, `pack.py`)

---

## Phase 1: Understand the Edit

1. **Parse user request** — What text to change, where, and how
2. **Locate target** — Use Document Map or `find_text_in_document` to find the target
3. **Select mode** — Choose the most efficient editing path (see Mode Selection below)
4. **Confirm with user** — For large changes, show preview before executing

## Phase 2: Mode Selection

### Pre-check: 文档已含修订时的防混入确认 (MANDATORY)

执行任何**非修订模式**编辑前，先检查文档是否已含修订（来源：word-read Document Map 的
"Tracked Changes" 节 / `.word-agent/{name}.map.md` sidecar / `mcp__docx-mcp__get_tracked_changes`）：

```
IF 文档已含 N 处修订 (N > 0) AND 用户请求的不是修订模式:
  → 必须先警告用户并等待确认：
    "文档已含 {N} 处修订，直接修改会混入修订流（后续无法区分原有修订与本次改动），
     是否改用修订模式？(A) 改用修订模式 (B) 仍然直接修改 (C) 取消"
  → 仅在用户明确选择 B 后才执行非修订编辑
```

### Mode Selection Rules

```
IF user says "从零写" or "新建文档" or "create document" or "write from scratch"
  AND the document is large / multi-section / contains tables or figures
  → Script Build Mode (write ONE build_docx.py, run it once — deterministic)

ELIF user says "从零写" or "新建文档" or "create document" or "write from scratch"
  → New Document Mode (create_document + add_heading + add_paragraph)
  → On the 2nd failed build operation, STOP and switch to Script Build Mode

ELIF user says "修订模式" or "tracked changes" or "保留修改痕迹"
  → Native Tracked Changes Mode (word-mcp-live, preferred)
  → IF word-mcp-live unavailable → Legacy Tracked Changes Mode (XML fallback)

ELIF change is word/phrase replacement ("把X改成Y")
  → Precise Replace Mode (search_and_replace)

ELIF change is rewriting a paragraph under a specific heading
  → Block Replace Mode (replace_paragraph_block_below_header)

ELIF change is replacing content between two known anchors
  → Anchor Replace Mode (replace_block_between_manual_anchors)

ELIF change is inserting new content
  → Insert Mode (insert_line_or_paragraph_near_text)

ELIF change is deleting a paragraph
  → Delete Mode (delete_paragraph)

ELIF change is adding a heading
  → Header Insert Mode (insert_header_near_text)

ELIF user says "插入公式" or "insert equation" or "add formula"
  → Equation Insert Mode (word-mcp-live insert_equation)

ELIF user says "插入引用" or "cross-reference" or "引用图/表/式"
  → Cross-Reference Insert Mode (word-mcp-live insert_cross_reference)
```

## Phase 3: Execute

### Precise Replace Mode

```
1. Call search_and_replace(file_path, old_text, new_text)
2. If fails → try python-docx-replace via Bash:
   python3 -c "
   from docx import Document
   from docx_replace import docx_replace
   doc = Document('{file_path}')
   docx_replace(doc, '{old_text}', '{new_text}')
   doc.save('{file_path}')
   "
3. If still fails → fall back to XML edit
```

### Block Replace Mode

```
1. Identify target heading from Document Map
2. Call replace_paragraph_block_below_header(file_path, header_text, new_content)
```

### Insert Mode

```
1. Identify anchor text (existing text near insertion point)
2. Call insert_line_or_paragraph_near_text(file_path, anchor_text, new_text, position="after")
```

### Delete Mode

```
1. Identify paragraph index from Document Map
2. Call delete_paragraph(file_path, paragraph_index)
```

### Native Tracked Changes Mode (Preferred)

Uses word-mcp-live with `track_changes: true` for native revision marks. No XML manipulation needed.

```
1. For replacement:
   mcp__word-mcp-live__replace_text(file_path, old_text, new_text, track_changes=true)

2. For insertion:
   mcp__word-mcp-live__insert_text(file_path, anchor_text, new_text, position="after", track_changes=true)

3. For deletion:
   mcp__word-mcp-live__delete_text(file_path, target_text, track_changes=true)

4. For paragraph rewrite:
   mcp__word-mcp-live__edit_text(file_path, old_text, new_text, track_changes=true)
```

**Advantages over XML mode:**
- Single MCP call per edit (no unpack/edit/pack triple)
- Word-native revision marks with correct author/date
- No risk of malformed OOXML
- Author set via `MCP_AUTHOR` environment variable (default: "Claude")

**When to fall back to Legacy mode:**
- word-mcp-live server is not available
- Edit spans across complex nested structures (tables within tracked changes)
- MCP call returns error

See `../../references/tracked_changes.md` for full parameter reference.

### Legacy Tracked Changes Mode (XML Fallback)

For edits that must show revision marks when word-mcp-live is unavailable:

```
1. Unpack document:
   python3 scripts/office/unpack.py document.docx unpacked/

2. Read target location in unpacked/word/document.xml

3. Apply tracked change XML:
   - For replacement: wrap old text in <w:del>, add new text in <w:ins>
   - For insertion: add <w:ins> block
   - For deletion: wrap text in <w:del>, change <w:t> to <w:delText>
   - Author: "Claude", Date: current ISO timestamp

4. Repack:
   python3 scripts/office/pack.py unpacked/ output.docx --original document.docx
```

**Tracked Changes XML patterns:**

Replacement ("30 days" → "60 days"):
```xml
<w:del w:id="1" w:author="Claude" w:date="2026-04-26T00:00:00Z">
  <w:r><w:rPr>{copy original rPr}</w:rPr><w:delText>30</w:delText></w:r>
</w:del>
<w:ins w:id="2" w:author="Claude" w:date="2026-04-26T00:00:00Z">
  <w:r><w:rPr>{copy original rPr}</w:rPr><w:t>60</w:t></w:r>
</w:ins>
```

**Critical rules for tracked changes:**
- Replace entire `<w:r>` elements, never inject tags inside a run
- Copy the original `<w:rPr>` formatting block into tracked change runs
- Use `<w:delText>` inside `<w:del>`, never `<w:t>`
- Each `w:id` must be unique across the document

### Equation Insert Mode

Requires word-mcp-live. Accepts LaTeX input, converts to OMML (Word-native equation format).

```
1. Collect from user:
   - LaTeX expression (e.g., "E = mc^2")
   - Display mode (display=centered on own line, inline=within text)
   - Equation number (e.g., "(1)" — optional, for display equations)
   - Position (after which text to insert)

2. Insert equation:
   mcp__word-mcp-live__insert_equation(
     file_path, latex="{expression}",
     display=true/false, equation_number="(1)",
     position="after", anchor_text="{anchor}"
   )

3. If word-mcp-live unavailable, fall back to OfficeCLI (cross-platform, no live Word needed):
   officecli add "{file}" "/body" --type equation --prop latex="{expression}" --json
   → Then MANDATORY: python3 scripts/normalize_fonts.py "{file}" --unify
   → If OfficeCLI also unavailable, warn: "公式插入需要 word-mcp-live 或 officecli。"
```

See `../../references/equation_crossref.md` for LaTeX patterns and OMML details,
and `../../references/officecli.md` for the OfficeCLI equation/field backend.

### Field Insert Mode (OfficeCLI)

For writing Word fields (PAGE, NUMPAGES, REF, PAGEREF, SEQ, STYLEREF, IF) that our MCP stack cannot author directly:

```
officecli add "{file}" "/body" --type field --prop instr="PAGEREF _Toc1 \\h" --json
→ Then MANDATORY: python3 scripts/normalize_fonts.py "{file}" --unify
```

Note: property name is `instr` (not `instrtext`). See `../../references/officecli.md`.
For simple cross-references prefer word-mcp-live `insert_cross_reference` (auto-updates numbering).

### Cross-Reference Insert Mode

Creates live cross-references that update when the document changes.

```
1. Collect from user:
   - Reference type: heading / figure / table / equation / bookmark
   - Target: which heading/figure/table to reference
   - Display format: label_number ("图1") / number_only ("1") / page / text

2. Insert cross-reference:
   mcp__word-mcp-live__insert_cross_reference(
     file_path, ref_type="{type}", ref_target="{target}",
     ref_format="label_number",
     position="after", anchor_text="{anchor}"
   )

3. If word-mcp-live unavailable:
   → Fall back to plain text reference (e.g., manually type "图1")
   → Warn: "已插入纯文本引用。建议安装 word-mcp-live 以使用自动更新的交叉引用。"
```

See `../../references/equation_crossref.md` for reference types and format options.

---

## Phase 4: Verify & Font Normalization

After executing edits:
1. Read the modified section to confirm changes applied correctly
2. If tracked changes mode, suggest user open in Word to review
3. Suggest running word-checker if the edit affected figures/tables/references

### MANDATORY: Font Normalization

**Before returning the document to the user, ALWAYS run:**
```bash
python3 scripts/normalize_fonts.py "{file_path}" --unify
```
This fixes theme font references, bare runs, and missing eastAsia attributes introduced by MCP operations. This step is non-optional — see `../../references/font_normalization.md`.

### Script Build Mode (整篇建文档的首选路径 — 确定性、防死循环)

**When to use:** 从零创建一篇较大的、多节的、或含表格/插图的文档。这是此类任务的**默认且首选**路径，优先于逐调用的 New Document Mode。

**为什么是首选（根因）：** 把整篇 = 样式 + 全部正文 + 表 + 图，写进**一个 `.py` 脚本文件**，用 Write 工具落盘后 `python3` 执行**一次**。这一次成型、确定、可控，从根本上规避了三个会导致 agent 卡死循环的陷阱：

1. **禁止内联拼 Python** — NEVER 用 `python3 -c "..."` 或 `python3 << 'PYEOF'` 把多段中文正文、含引号/标点的内容、或含中文的文件路径塞进 shell 包裹的字符串。外层 shell 引号 + 内层模板引号 + 内容自带引号三重碰撞 → `SyntaxError`。LLM 失败后整块重写代码是非确定性的，修一个冒一个，永不收敛。**始终用 Write 工具把代码写进一个 `.py` 文件**（内容作为正常的 Python 字符串字面量，无 shell 转义），再 `python3 build_docx.py` 执行。
2. **一次成型，无超长串行链** — 不把创建碎成几十上百次 add_heading/add_paragraph/逐表逐图的 MCP 往返。脚本里循环写完，杜绝中途半成品与位置漂移。
3. **数据与代码分离** — 大段正文、表格数据建议从源文件（CSV/JSON/已有 docx）读入，或作为脚本顶部的 Python 列表/字典，绝不嵌进命令行。

**Workflow:**

```
1. 用 Write 工具创建 {scratchpad}/build_docx.py：
   - 顶部：from docx import Document; Pt/Cm; WD_ALIGN_PARAGRAPH; qn
   - 先改内置样式（Heading 1/2/3、Normal），中英文字体配对设置（见 Rule 3）
   - 正文/表/图数据作为 Python 数据结构或从源文件读入
   - 循环写入：每段一次 add_paragraph(指定 style_name)；表格逐行填；图 add_picture
   - doc.save(output_path)
2. 执行一次：python3 {scratchpad}/build_docx.py
3. 若执行报错 → 用 Edit 工具定点修脚本里的那一行，重跑。
   ⛔ 熔断：同一构建脚本连续失败 2 次仍未跑通 → STOP，向用户报告报错原文与卡点，
      不要无限重写整段代码。绝不退回内联 python3 -c 拼字符串。
4. 独立核验产物：读回 docx，抽查标题数、表格列数（防塌列）、图片数、字体。
5. 运行字体归一化门禁：python3 scripts/normalize_fonts.py "{output_path}" --unify
```

> 这条路径就是当 New Document Mode 在大文档上卡进"反复修复 Python 引号语法错误"死循环时，应当采用的确定性方案。遇到该症状，立即切到本模式。

### New Document Mode

> ⚠️ **仅用于小型、纯文本、无表无图的文档。** 大文档/多节/含表图 → 改用上面的 Script Build Mode。
> ⛔ **熔断规则：** 若任一构建操作（改样式 heredoc、add_* 调用）连续失败 2 次，**立即停止逐调用方式，切换到 Script Build Mode**。NEVER 在循环里反复内联拼 `python3 -c "..."` / `<< 'PYEOF'` 字符串——这正是历史死循环的根因。

#### Critical Rules (防止字体混乱、标题不一致、目录失效)

**Rule 1: 样式先行，禁止直接格式化**
- 所有格式通过段落样式 (style) 控制，NEVER 对单个段落调用 `format_text` 设字体字号
- 先定义好所有样式，再写入内容。写入时只指定 `style_name`

**Rule 2: 使用 Word 内置标题样式（Heading 1/2/3）**
- 标题必须用 Word 内置的 `Heading 1`, `Heading 2`, `Heading 3` 样式
- 可以修改内置样式的外观（字体、字号），但 NEVER 创建自定义标题样式
- 这是 TOC 自动目录能工作的前提条件

**Rule 3: 中英文字体必须配对设置**
- 每个样式必须同时设置 `eastAsia`（中文字体）和 `ascii`/`hAnsi`（英文字体）
- 常见配对：宋体 + Times New Roman, 黑体 + Arial, 楷体 + Times New Roman
- 绝不能只设一个，否则 Word 会用默认字体填充另一个

**Rule 4: 一段一次写入**
- 每个段落用一次 `add_paragraph` 写完，NEVER 分多次追加文本到同一段落
- 多次写入会创建多个 `<w:r>` run，每个 run 可能携带不同的 `<w:rPr>` 格式

**Rule 5: TOC 必须用 field code 插入**
- 通过 XML 插入 TOC 字段（见 word-format SKILL.md TOC 章节）
- 绝不能用纯文本模拟目录

---

Two paths depending on whether user provides a template or a format spec:

**Path A: Template-based (preferred, 最可靠)**

```
1. User provides template.docx
   → copy_document(template_path, output_path)
   → All styles, page setup, headers/footers, TOC field are inherited

2. word-reader analyzes template:
   → Identify existing heading styles and their formatting
   → Identify placeholder text / sections to replace

3. Write content section by section:
   → For each section heading already in template:
     replace_paragraph_block_below_header(output_path, heading, content)
   → For missing sections:
     insert_line_or_paragraph_near_text(output_path, anchor, content, "after")
   → Each paragraph written in ONE call with style_name matching template styles

4. Route to word-table-figure for tables/figures
5. Route to word-reference for reference list
6. Run word-checker as final gate
```

**Path B: Format spec-based (from blank)**

```
1. create_document(output_path)

2. Parse format spec into style rules (ask user confirm):
   - Page: A4, margins
   - Heading 1: 黑体/Arial, 16pt, bold, center
   - Heading 2: 黑体/Arial, 14pt, bold, left
   - Heading 3: 黑体/Arial, 13pt, left
   - Body: 宋体/Times New Roman, 12pt, first-line indent 2字符, 1.5倍行距
   - Caption (表/图): 宋体/Times New Roman, 10.5pt, center

3. Modify built-in heading styles via python-docx (NOT create_custom_style):
   python3 << 'PYEOF'
   from docx import Document
   from docx.shared import Pt, Cm
   from docx.enum.text import WD_ALIGN_PARAGRAPH

   doc = Document(output_path)

   # Modify built-in Heading 1
   h1 = doc.styles['Heading 1']
   h1.font.name = 'Arial'             # English font
   h1.font.size = Pt(16)
   h1.font.bold = True
   h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
   # Set Chinese font via XML
   from docx.oxml.ns import qn
   h1.font.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

   # Modify built-in Heading 2
   h2 = doc.styles['Heading 2']
   h2.font.name = 'Arial'
   h2.font.size = Pt(14)
   h2.font.bold = True
   h2.font.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

   # Modify built-in Heading 3
   h3 = doc.styles['Heading 3']
   h3.font.name = 'Arial'
   h3.font.size = Pt(13)
   h3.font.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

   # Modify Normal (body text base)
   body = doc.styles['Normal']
   body.font.name = 'Times New Roman'
   body.font.size = Pt(12)
   body.font.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
   body.paragraph_format.first_line_indent = Cm(0.74)  # 2字符
   body.paragraph_format.line_spacing = 1.5

   # Page setup
   for section in doc.sections:
       section.page_width = Cm(21.0)
       section.page_height = Cm(29.7)
       section.top_margin = Cm(2.54)
       section.bottom_margin = Cm(2.54)
       section.left_margin = Cm(3.17)
       section.right_margin = Cm(3.17)

   doc.save(output_path)
   PYEOF

4. Build document structure top-down:
   → add_heading(output_path, "摘  要", level=1)
   → add_paragraph(output_path, abstract_text)  # inherits Normal style
   → add_heading(output_path, "第1章 绪论", level=1)
   → add_heading(output_path, "1.1 研究背景", level=2)
   → add_paragraph(output_path, section_text)
   → ... continue for all sections
   → Each add_paragraph inherits Normal style automatically (fonts correct)
   → Each add_heading inherits modified Heading N style (fonts correct)

5. Insert TOC field via word-format module (XML field code, NOT plain text)
6. Route to word-table-figure for tables/figures
7. Route to word-reference for reference list
8. Run word-checker as final gate
```

**User Confirmation Points:**
- After step 2 (Path B): "格式规则解析如下，是否正确？"
- After building structure: "文档大纲如下，确认后开始填写内容"
- After completion: Show word-checker results

**Common Anti-Patterns (NEVER DO):**
- ❌ `format_text(p_idx, font="宋体")` — 只设中文字体，英文变 Calibri
- ❌ `create_custom_style("MyHeading1", ...)` — 自定义标题样式，TOC 找不到
- ❌ 分两次写同一段落 — 产生两个 run，可能字体不同
- ❌ `add_paragraph(text); format_text(p_idx, ...)` — 先写后格式化，应该用样式
- ✅ 修改内置样式 → 写入内容时自动继承 → 全文一致

---

## Batch Editing

When user requests multiple changes:
1. List all changes and confirm with user
2. Execute in document order (top to bottom) to avoid position shifts
3. For multiple search_and_replace calls, execute sequentially
4. Report results for each change

---

## Live Editing Mode

When the orchestrator detects that Word has the target document open (via `get_active_document`), all edits go through word-mcp-live's live automation. Each operation appears instantly in the Word UI.

### Behavior Differences from File Mode

| Aspect | File Mode | Live Mode |
|--------|-----------|-----------|
| Write tool | word-document-server | word-mcp-live |
| Changes visible | After reopening file | Immediately in Word |
| Font normalization | Runs immediately | Deferred (file locked) |
| Undo support | No (use document copy) | Yes (`undo_last_operation`) |
| Tracked changes | Native or Legacy XML | Native only (track_changes=true) |

### Rules

- **No mixed modes** — Never use word-document-server write tools and word-mcp-live live tools on the same file in the same session
- **Deferred font normalization** — File is locked by Word; run `normalize_fonts.py --check-lock` to detect. Warn user to close Word before normalizing, or defer to next session
- **Each MCP call = one undo step** — User can undo individual operations via "撤销"

See `../../references/live_editing.md` for platform detection and full reference.

---

## Bulk Edit via Markdown Mode

For large-scale edits (10+ changes simultaneously), use adeu to convert the document to Markdown, apply CriticMarkup edits, and write back. This is significantly more token-efficient than making 10+ individual MCP calls.

### Trigger Conditions

```
IF number of planned changes >= 10
  OR user says "批量修改" / "bulk edit"
  OR word-reviewer Phase 3 has >= 10 revision items
THEN → suggest Bulk Edit via Markdown Mode
```

### Pipeline

```
Step 1: Extract document to Markdown
  python3 -c "
  from adeu import RedlineEngine
  engine = RedlineEngine('{file_path}')
  md_text = engine.to_markdown()
  print(md_text)
  "

Step 2: Generate CriticMarkup edits
  Apply all planned changes as CriticMarkup syntax:
  - Insertion: {++new text++}
  - Deletion: {--old text--}
  - Replacement: {~~old text~>new text~~}

Step 3: Validate changes
  python3 -c "
  from adeu import ModifyText
  mt = ModifyText('{file_path}')
  result = mt.validate(critic_markup_text)
  print(result)
  "
  → If validation fails (ambiguous matches) → fall back to individual MCP calls

Step 4: Apply changes atomically
  python3 -c "
  from adeu import ModifyText
  mt = ModifyText('{file_path}')
  mt.apply(critic_markup_text, track_changes=True, output='{output_path}')
  "

Step 5: Font normalization gate
  python3 scripts/normalize_fonts.py "{output_path}" --unify
```

### Fallback

If adeu is not installed or validation fails on any edit, fall back to individual MCP calls (standard word-edit modes). Never apply partially validated CriticMarkup.

See `../../references/adeu_integration.md` for CriticMarkup syntax and SDK reference.

---

## Phase 5: Undo Support (Live Mode Only)

When operating in live editing mode, each word-mcp-live operation can be undone individually:

```
User: "撤销" / "undo" / "回退上一步"
  → mcp__word-mcp-live__undo_last_operation()
  → Equivalent to Ctrl+Z in Word
  → Can be called multiple times for multi-step undo

User: "撤销最近3步"
  → Call undo_last_operation() 3 times sequentially
```

**Undo is NOT available in file mode.** For file-mode safety, word-edit always works on a copy (via `copy_document`) for destructive operations, and the original remains as backup.

## Shared Resources

- `../../references/tool_routing.md` — Tool selection priority and fallback rules
- `../../references/token_budget.md` — Token efficiency rules
- `../../references/document_creation_rules.md` — New document anti-pattern rules (字体配对、内置样式、TOC)
- `../../references/tracked_changes.md` — Native vs Legacy tracked changes reference
- `../../references/live_editing.md` — Live editing platform detection and mode rules
- `../../references/adeu_integration.md` — adeu Markdown bulk editing pipeline
- `../../references/equation_crossref.md` — Equation (LaTeX→OMML) and cross-reference insertion
