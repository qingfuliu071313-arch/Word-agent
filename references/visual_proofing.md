# 可视化排版校对（Visual Proofing）

## 目的

编辑/排版操作只保证 XML 层正确，**不保证视觉效果正确**。字体配对失败、表格溢出、意外分页、行距异常等问题只有"看到渲染结果"才能发现。本模块把 docx 渲染成 PNG，让 AI 用视觉直接校对排版。

核心脚本：`scripts/render_preview.py`

## 渲染后端

| 后端 | 保真度 | 条件 | 说明 |
|------|-------|------|------|
| `word` | ★★★ ground truth | macOS + Word 已安装 | Word 原生渲染引擎，与用户实际所见 100% 一致；修订/批注以 Word 标准气泡显示 |
| `libreoffice` | ★★ 近似 | 全平台，需 LibreOffice | 分页/断行可能与 Word 有细微差异；字体、表格、修订标记基本可靠 |

`--backend auto`（默认）优先 Word，失败自动降级 LibreOffice 并在 warnings 中说明。

**判断规则：** 检查"分页位置 / 每页行数 / 孤行寡行"必须用 `word` 后端；检查"字体是否统一 / 表格结构 / 修订是否存在"两个后端均可信。

## 用法

```bash
# 标准调用（技能管线内使用 --json）
python3 scripts/render_preview.py paper.docx --json

# 只渲染前 3 页（校对场景首选，省 Token）
python3 scripts/render_preview.py paper.docx --pages 1-3 --json

# 指定输出目录（避免污染用户文档目录）
python3 scripts/render_preview.py paper.docx --outdir /path/to/preview --json

# 只要 PDF 不要 PNG（交付给用户看）
python3 scripts/render_preview.py paper.docx --format pdf
```

输出：`{outdir}/{stem}.pdf` + `{stem}_p001.png` 等。默认 outdir 为 `{文档同目录}/{stem}_preview/`。

JSON 返回：`{status, backend, pdf, page_count, pages: [...], warnings: [...]}`

## 校对工作流

```
1. 渲染: render_preview.py {file} --pages {关键页} --json
2. 逐页 Read PNG 文件（Read 工具原生支持图片）
3. 按检查清单逐项核对
4. 发现问题 → 定位到段落/样式 → 路由到 word-format / word-table-figure 修复
5. 修复后重新渲染同一页对比确认
```

### 检查清单

| 类别 | 检查项 |
|------|--------|
| 字体 | 中英文字体是否统一配对；有无个别段落/run 字体突变（视觉上"跳字体"）；粗细是否符合预期 |
| 段落 | 首行缩进是否一致（中文 2 字符）；行距是否均匀；段前段后间距有无异常放大 |
| 标题 | 各级标题字号层级是否递减；编号是否连续；标题与正文间距 |
| 表格 | 是否溢出页面右边界；三线表线型是否正确；表头是否重复；单元格文字是否被截断 |
| 图片 | 是否超出版心；题注位置（图下表上）；有无变形拉伸 |
| 分页 | 标题是否孤悬页尾；表格是否被硬拆跨页；有无大面积空白页 |
| 页眉页脚 | 页码位置与格式；页眉内容与章节是否对应 |
| 修订/批注 | 投稿版不应有任何修订标记和批注气泡（word-submit 清理后必查） |

## Token 预算规则

- **默认只渲染受影响的页**：编辑了第 5 节 → 先用 outline 定位大致页码，渲染该范围，不要全文档渲染
- 全文档校对时默认 `--dpi 120`（约 1000×1400px/页，文字可读且单图 Token 可控），上限 20 页（`--max-pages`）
- 每次 Read 一页，发现问题即停，不要机械读完所有页
- 修复-复查循环只重渲染出问题的页（`--pages N`）

## 何时触发

| 场景 | 是否渲染 |
|------|---------|
| word-format 批量排版完成后 | ✅ 渲染首页 + 1 个正文页 + 1 个含表格页抽查 |
| word-table-figure 建表/插图后 | ✅ 渲染表/图所在页 |
| word-submit 生成投稿版后 | ✅ 抽查确认无修订/批注残留 |
| 用户说"检查排版/看看效果/渲染/预览" | ✅ word-check Mode E |
| 单点文字替换（light-op） | ❌ 不渲染，normalize_fonts 安全门足够 |
| 纯读取/分析任务 | ❌ |

## 故障处理

| 症状 | 处理 |
|------|------|
| Word 后端 -1708 错误 | 脚本已内置就绪轮询；仍失败则 auto 模式自动降级 LibreOffice |
| 首次运行弹出"允许控制 Microsoft Word"授权 | 提示用户点击允许（一次性） |
| 两个后端都不可用 | 提示安装 LibreOffice：`brew install --cask libreoffice`；退回 `convert_to_pdf` MCP 工具（无 PNG） |
| PNG 生成失败 | 需要 pymupdf（`pip install pymupdf`）或 poppler 的 pdftoppm |
