# OfficeCLI 后端集成参考

OfficeCLI（`officecli`，Homebrew `officecli`，测试版本 1.0.132）是一个单二进制 Office 自动化 CLI。word-agent 只把它作为**补充后端**，用于当前 MCP 栈缺失的几类 OOXML 元素创建能力。

**定位：** P4-alt 后端（与 adeu 同层的可选路径），仅用于下表中"✅ 已验证"的能力。**不替代**主力 MCP 管线，不用于常规读写/格式化/修订。

## 安装与可用性检测

```bash
brew install officecli          # macOS
officecli --version             # 可用性检测
```

不可用时跳过 OfficeCLI 路由，回退到 XML 手写或提示能力缺失。

## 验证矩阵（2026-07-09 实测，macOS + Word 环境）

| 能力 | 结果 | 说明 |
|------|------|------|
| LaTeX → OMML 公式 | ✅ 已验证 | `add --type equation --prop latex=`；Word 渲染正确 |
| Mermaid → 原生形状 | ✅ 已验证 | `add --type diagram --prop mermaid=`；渲染为可编辑形状组 |
| 文本框创建 | ✅ 已验证 | `add --type textbox --prop text=`；定位需自给坐标 |
| 形状创建 | ✅ 已验证 | `add --type shape --prop type=rect --prop text=` |
| 图表插入 | ✅ 已验证 | `add --type chart --prop data="S1:1,2,3"`（缺 data 会报错） |
| 域编写 | ✅ 已验证 | `add --type field --prop instr="PAGE"`（属性名是 `instr`，非 `instrtext`） |
| 内容控件 SDT | ✅ 已验证 | `add --type sdt --prop tag=` |
| **TOC 页码刷新** | ❌ **不可用** | `refresh` 帮助明确 "Word + **Windows** required"；macOS 实测失败："Word backend unavailable and HTML fallback failed"。**不集成** |
| **无 Word 布局计算** | ❌ **不可用** | 同上，自研 HTML fallback 对本测试文档失败。**不集成** |

> ⚠️ TOC 页码刷新保持现有方案：word-format 插入 TOC 域后由用户在 Word 中更新域（或走 word-mcp-live 实时模式）。OfficeCLI 在此无优势。

## 命令语法（仅已验证能力）

```bash
# 公式（LaTeX 自动转 OMML）
officecli add "{file}" "/body" --type equation --prop latex="E = mc^2" --json

# Mermaid 图 → 原生可编辑形状
officecli add "{file}" "/body" --type diagram --prop mermaid="graph LR; A-->B" --json

# 文本框（建议加坐标，否则堆在左上角重叠）
officecli add "{file}" "/body" --type textbox --prop text="内容" --json

# 形状
officecli add "{file}" "/body" --type shape --prop type=rect --prop text="盒子" --json

# 图表
officecli add "{file}" "/body" --type chart --prop data="Series1:1,2,3" --json

# 域（PAGE / NUMPAGES / REF / PAGEREF / SEQ / STYLEREF / IF ...）
officecli add "{file}" "/body" --type field --prop instr="PAGEREF _Toc1 \\h" --json

# 内容控件
officecli add "{file}" "/body" --type sdt --prop tag="ControlName" --json

# 读取/定位（path 用 XPath 风格；query 支持 CSS 选择器）
officecli get "{file}" "/body" --json
officecli query "{file}" "p:first-child" --json
```

path 定位用 XPath 风格（`/body/p[1]`、`/body/oMathPara[1]`），返回结果里会给出新元素的实际路径（如 `Added equation at /body/oMathPara[1]`）。

## ⚠️ 强制字体安全门（MANDATORY）

OfficeCLI 与 MCP 工具一样，写入的 run 常缺 `w:rFonts`（实测文本框文字为裸 run，no_font_spec）。**任何 OfficeCLI 写操作后，必须运行字体门**，与其他写后处理一致：

```bash
python3 scripts/normalize_fonts.py "{file}" --unify
```

见 `font_normalization.md`。这一步不可省略。

## resident 模式（多步操作提速，可选）

连续多次操作同一文档时，可先 `officecli open {file}` 让文档常驻内存，结束时 `officecli close {file}` 落盘释放；或用 `officecli batch {file} --commands '[...]'` 单次 open/save 批量执行。**注意：** 常驻或 batch 期间磁盘文件未落盘，其他程序（含 normalize_fonts.py）读取前必须先 `officecli save` 或 `close`，否则读到旧文件。

## 何时用 OfficeCLI vs 现有路径

| 需求 | 用什么 |
|------|--------|
| 插入公式 | OfficeCLI equation（优于手写 OMML 或 word-mcp-live insert_equation） |
| 流程图/示意图 | OfficeCLI diagram（Mermaid）；无则退回外部生图 + add_picture |
| 创建文本框/形状 | OfficeCLI（我们 MCP 栈无此能力，仅能提取文本框） |
| 写域（PAGEREF 等） | OfficeCLI field；简单交叉引用仍优先 word-mcp-live insert_cross_reference |
| 常规文字/段落/表格/格式 | **保持现有 MCP 管线**，不用 OfficeCLI |
| TOC 页码刷新 | **不用 OfficeCLI**（macOS 不可用）；用户 Word 更新域 |
