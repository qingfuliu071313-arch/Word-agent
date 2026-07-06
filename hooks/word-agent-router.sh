#!/bin/bash
# Word-Agent Smart Routing Hook
# Two-tier detection:
#   Tier 1 — Is this about a Word document?
#   Tier 2 — Is the operation complex enough to warrant the skill pipeline?
#
# Heavy operations → route through word-agent skills (saves tokens on complex workflows)
# Light operations → read-only MCP queries only (everything else goes through skills)

set -e

# Graceful degradation: jq is required for JSON parsing/output.
# If jq is missing, exit silently instead of breaking the prompt flow.
if ! command -v jq > /dev/null 2>&1; then
  exit 0
fi

INPUT=$(cat)
# Claude Code sends the prompt in .prompt for UserPromptSubmit events;
# .user_prompt is kept as a fallback for older harness versions.
USER_PROMPT=$(echo "$INPUT" | jq -r '.prompt // .user_prompt // empty')

if [ -z "$USER_PROMPT" ]; then
  exit 0
fi

# ── Tier 1: Word context detection ──
WORD_CONTEXT='(\.(docx|doc)\b|[Ww]ord\s*(文档|document|doc)|docx|\.doc\b)'

if ! echo "$USER_PROMPT" | grep -iE "$WORD_CONTEXT" > /dev/null 2>&1; then
  # No Word file mentioned — pass through silently
  exit 0
fi

# ── Tier 2: Complexity classification ──

# HEAVY indicators: multi-step, whole-document, or specialized workflows.
# Deliberately narrow: single-point reads and small text edits stay LIGHT so
# they don't pay the full skill-pipeline cost (SKILL load + agent spawn).
HEAVY_PATTERNS='(排版|格式化|改格式|格式[^。，,]{0,10}(修改|调整|要求)|(修改|调整)[^。，,]{0,10}格式|按[^。，,]{0,12}(要求|模板|规范)|模板|template|format\s*(entire|whole|document|all)|审稿|审阅|修订|revision|review|tracked\s*change|修订模式|投稿|submit|clean\s*copy|删除批注|接受修订|检查引用|交叉引用|cross.?ref|检查格式|格式验证|compliance|对比|比较|compare|diff|参考文献|bibliography|citation\s*format|三线表|three.?line|生成目录|TOC|table\s*of\s*content|批量|bulk|batch|所有|全部|整篇|每[个一]|all\s*(paragraph|heading|table|figure)|拆分|split|合并|merge|从零写|新建文档|create\s*document|write\s*from\s*scratch|水印|watermark|PII|结构检查|structural|paraId|bookmark|布局检查|layout\s*diag|公式|equation)'

if echo "$USER_PROMPT" | grep -iE "$HEAVY_PATTERNS" > /dev/null 2>&1; then
  # HEAVY: Complex operation — route through word-agent skills
  CONTEXT="[WORD-AGENT ROUTING: HEAVY OPERATION]
A complex Word document operation was detected. Invoke the appropriate word-agent skill:
  - Formatting/排版/目录 → word-agent:word-format
  - Content editing/内容编辑 → word-agent:word-edit
  - Review & revision/审稿修订 → word-agent:word-review
  - Quality check/检查 → word-agent:word-check
  - Submission prep/投稿/拆分合并 → word-agent:word-submit
  - References/参考文献/脚注 → word-agent:word-reference
  - Tables & figures/表格图片 → word-agent:word-table-figure
  - Read & analysis/读取分析对比 → word-agent:word-read
  - Multi-step or unsure → word-agent:word-orchestrate
Do NOT call MCP tools directly for these operations — the skill pipeline handles font pairing, Document Map caching, font normalization, and style-first workflow. See docs/CLAUDE.md for the full routing table."

  jq -n --arg ctx "$CONTEXT" '{"hookSpecificOutput": {"hookEventName": "UserPromptSubmit", "additionalContext": $ctx}}'
  exit 0
fi

# LIGHT: simple query or small single-point edit — handled directly, no skill load
PLUGIN_ROOT="${CLAUDE_PLUGIN_ROOT:-<word-agent plugin root>}"
CONTEXT="[WORD-AGENT ROUTING: LIGHT OPERATION]
A Word document was mentioned and the request appears lightweight. Handle it directly — do NOT load a word-agent skill for this:

READ-ONLY QUERIES — call these MCP tools directly:
  get_document_info, get_document_outline, get_document_text,
  find_text_in_document, get_paragraph_text_from_document,
  get_all_comments, get_comments_by_author, validate_document_footnotes,
  list_available_documents

SMALL TEXT EDITS (single-point replace/insert/delete of plain text, no formatting changes) — you may call search_and_replace / insert_line_or_paragraph_near_text / delete_paragraph / add_paragraph directly, then MUST run the font-safety gate:
  python3 \"$PLUGIN_ROOT/scripts/normalize_fonts.py\" \"<file>\" --json
(default pairing mode, NOT --unify — a one-word edit must never rewrite the whole document's fonts)

ESCALATE to the appropriate word-agent:* skill when ANY of these hold:
  - the edit touches fonts/styles/formatting → word-format
  - more than ~3 scattered edit locations, or preview/confirmation is warranted → word-edit
  - the document contains tracked changes (check the .word-agent/ sidecar map next to the file if one exists), or the user wants revision marks → word-edit
  - full structural analysis / Document Map / comparison → word-read
  - a direct attempt fails or the target text is ambiguous → word-edit"

jq -n --arg ctx "$CONTEXT" '{"hookSpecificOutput": {"hookEventName": "UserPromptSubmit", "additionalContext": $ctx}}'
exit 0
