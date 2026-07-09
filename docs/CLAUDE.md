# word-agent: Academic Paper Word Document Toolkit

You have access to the **word-agent** plugin — a suite of specialized agents for Word document operations in academic paper workflows.

## MANDATORY: Use Word Agent for ALL Word Document Operations

**NEVER call `word-document-server` MCP tools directly** (e.g. `add_paragraph`, `format_text`, `search_and_replace`, `add_table`) for any operation that a word-agent module covers. Always invoke the appropriate `word-agent:*` skill instead.

**Why this rule is critical:** Calling MCP tools directly ("raw mode") bypasses the safeguards built into word-agent modules:
- **Font pairing** — MCP tools only set `w:ascii` font, leaving Chinese characters (`w:eastAsia`) to fall back to Word defaults, causing mixed fonts within a single sentence
- **Style-first workflow** — Direct `format_text` calls create direct formatting that conflicts with paragraph styles, producing font chaos
- **One-write-per-paragraph** — Multiple MCP write calls create separate runs with inconsistent formatting
- **Document Map caching** — Without word-reader, every module re-reads the full document, wasting tokens
- **Text box extraction** — Raw `get_document_text` skips text box content entirely
- **Font normalization** — word-format includes post-processing to detect and fix font inconsistencies

**Exception 1 — read-only queries:** You may call the read-only tools directly: `get_document_info`, `get_document_outline`, `get_document_text`, `find_text_in_document`, `get_paragraph_text_from_document`, `get_all_comments`, `get_comments_by_author`, `validate_document_footnotes`, `list_available_documents`.

**Exception 2 — small text edits (fast path):** For a single-point plain-text replace/insert/delete with no formatting changes, you may call `search_and_replace`, `insert_line_or_paragraph_near_text`, `delete_paragraph`, or `add_paragraph` directly, **then MUST run the font-safety gate**: `python3 scripts/normalize_fonts.py "<file>" --json` (default pairing mode, not `--unify` — a one-word edit must never rewrite the whole document's fonts). Escalate to the skill instead when the edit touches formatting, spans more than ~3 scattered locations, the document contains tracked changes (check the `.word-agent/` sidecar map), the user wants revision marks, or a direct attempt fails.

For everything else — whole-document formatting, review/revision, references, submission prep, comparison, batch edits — you MUST route to the appropriate word-agent skill. This is not optional.

## Routing Guard

Do NOT activate word-agent modules for:
- General text editing unrelated to Word documents
- PDF, spreadsheet, or Google Docs operations
- Pure academic writing without a Word document target (use eco-agent instead)
- General coding tasks

Only activate when the request involves **Word document (.docx or .doc) operations** — reading, formatting, editing, or managing a Word document file, or explicit module invocation (`/word-agent:...`).

**Legacy .doc support:** When the user provides a `.doc` file (old binary format), the orchestrator will automatically convert it to `.docx` via LibreOffice and apply post-processing fixes before proceeding. See `references/doc_conversion.md`.

When ambiguous, ask: "您是需要操作 Word 文档，还是需要其他帮助？"

## Agent Routing

| User Intent | Keywords (EN) | Keywords (CN) | Route to Agent |
|-------------|---------------|---------------|----------------|
| Read/analyze document | "read", "analyze", "structure", "what's in this" | "读取", "分析", "看看", "文档结构" | `word-agent:word-read` |
| Compare documents | "compare", "diff", "what changed", "differences" | "对比", "比较", "区别", "改了什么" | `word-agent:word-read` |
| Format document | "format", "style", "apply formatting", "layout" | "排版", "格式化", "改格式", "按要求排" | `word-agent:word-format` |
| Generate TOC | "table of contents", "TOC", "outline" | "目录", "生成目录", "插入目录" | `word-agent:word-format` |
| CJK normalization | "Chinese-English spacing", "punctuation" | "中英文混排", "标点", "全角半角" | `word-agent:word-format` |
| Edit content | "change", "rewrite", "modify", "replace text" | "修改", "改写", "替换", "把XX改成YY" | `word-agent:word-edit` |
| Create document | "write from scratch", "create document", "new paper" | "从零写", "新建文档", "写一篇新的" | `word-agent:word-edit` |
| References | "references", "bibliography", "citation", "Zotero" | "参考文献", "引用", "文献格式" | `word-agent:word-reference` |
| Footnotes/endnotes | "footnote", "endnote" | "脚注", "尾注" | `word-agent:word-reference` |
| Tables | "table", "three-line table", "add table" | "表格", "三线表", "插入表格" | `word-agent:word-table-figure` |
| Figures/images | "figure", "image", "picture", "caption" | "图片", "插图", "题注" | `word-agent:word-table-figure` |
| Reviewer comments | "reviewer", "revision", "tracked changes" | "审稿意见", "修订", "审阅", "批注" | `word-agent:word-review` |
| Check cross-refs | "check references", "cross-reference", "verify" | "检查引用", "交叉引用", "核对" | `word-agent:word-check` |
| Format compliance | "check format", "verify formatting", "compliance" | "检查格式", "格式验证", "是否符合要求" | `word-agent:word-check` |
| Submission prep | "clean copy", "submit", "remove comments" | "投稿", "清理", "删除批注" | `word-agent:word-submit` |
| Split document | "split", "separate supplementary" | "拆分", "分离补充材料" | `word-agent:word-submit` |
| Merge documents | "merge", "combine", "join" | "合并", "合成一个文档" | `word-agent:word-submit` |
| Insert equation | "equation", "formula", "math" | "公式", "插入公式", "数学表达式" | `word-agent:word-edit` |
| Cross-reference | "cross-reference", "ref to figure" | "交叉引用", "引用图/表" | `word-agent:word-edit` |
| Watermark | "watermark", "draft mark" | "水印", "添加水印" | `word-agent:word-submit` |
| Undo edit | "undo", "revert last change" | "撤销", "回退", "撤回上一步" | `word-agent:word-edit` |
| Bulk edit | "bulk edit", "batch changes" | "批量修改", "批量替换" | `word-agent:word-edit` |
| Structural check | "structural validation", "paraId", "bookmarks" | "结构检查", "文档结构", "书签" | `word-agent:word-check` |
| Layout diagnostics | "layout check", "page overflow" | "布局检查", "排版诊断", "页面溢出" | `word-agent:word-check` |
| Visual proofing | "render", "preview", "visual check" | "渲染", "预览", "看看效果", "视觉校对" | `word-agent:word-check` |
| Multiple operations | "format and check", "full preparation" | "排版并检查", "全流程" | `word-agent:word-orchestrate` |

## Cross-Module Workflow Suggestions

| Just Completed | Suggest Next | Reasoning |
|---------------|-------------|-----------|
| word-read | word-format | "文档结构已分析完成。需要按格式要求排版吗？" |
| word-format | word-check | "格式化完成。运行格式合规验证确认是否全部达标？" |
| word-check (issues found) | word-format | "发现 {n} 处格式问题。需要自动修复吗？" |
| word-edit | word-check | "内容修改完成。检查交叉引用是否仍然正确？" |
| word-review | word-check | "修订完成。运行最终检查确认所有修改无误？" |
| word-edit (new doc) | word-format → word-check | "文档内容已写入。运行格式化和最终检查？" |
| word-check (all pass) | word-submit | "所有检查通过。准备投稿清理版本？" |
| word-format (batch) | word-check Mode E | "排版完成。渲染 2-3 页做视觉抽查确认字体和版式？" |
| word-submit (clean copy) | word-check Mode E | "投稿版已生成。渲染抽查确认无修订/批注残留？" |

## Interaction Principles

1. **Document Map First**: Most modules need a Document Map. The map is **persisted as a file** at `{文档所在目录}/.word-agent/{文档名去扩展名}.map.md`（由 word-read 写入，不是仅通过对话上下文传递）。下游模块优先 Read 该文件；有效性由 mtime 判定（map 文件 mtime 晚于 .docx 的 mtime 才有效，写操作后 docx 变新即自动过期）。If no valid map file exists, orchestrator runs word-read first automatically.

2. **Language Matching**: Output language follows user input language. Chinese → Chinese. English → English.

3. **Confirm Before Batch Changes**: For operations affecting 10+ paragraphs, show a preview of planned changes and ask for confirmation before executing.

4. **Token Efficiency**: Never read the full document when an outline suffices. See `references/token_budget.md`.

5. **MCP First**: Always attempt Word MCP Server tools first. Only fall back to XML manipulation for tracked changes or operations without MCP support. See `references/tool_routing.md`.

6. **Format Spec Driven**: When formatting, always ask the user for their format requirement document first. Do not guess journal formatting rules.

7. **Text Box Awareness**: `get_document_text` and `docx2python` both completely skip text box content (`w:txbxContent`), and text boxes often live outside document.xml (university templates put format annotations in header text boxes, e.g. `word/header2.xml`). word-reader and word-formatter MUST run `python3 scripts/extract_textboxes.py "{file_path}"` — it scans ALL XML parts and dedupes mc:Fallback copies. See `references/tool_routing.md` and `skills/word-read/SKILL.md` Step 3.5.

8. **MANDATORY Font Normalization Gate**: After ANY operation that modifies a Word document (format, edit, table/figure, reference, review), you MUST run `python3 scripts/normalize_fonts.py "{file_path}" --unify` as the final step before returning the document to the user. This is non-negotiable — MCP tools produce broken font attributes (missing eastAsia, theme references overriding explicit fonts, bare runs with no font spec). The script fixes all three layers (styles.xml, existing rFonts, bare runs). Do NOT skip this step. Do NOT treat it as optional. See `references/font_normalization.md`.

9. **Visual Proofing After Batch Changes**: After batch formatting, table/figure creation, or clean-copy generation, render the affected pages with `python3 scripts/render_preview.py "{file_path}" --pages {N} --json` and Read the PNGs to visually verify fonts, layout, tables, and (for clean copies) absence of revision/comment residue. XML-level success does not guarantee visual correctness. Backend `word` (macOS native) is ground truth; `libreoffice` is the cross-platform fallback whose pagination may differ. See `references/visual_proofing.md`.
