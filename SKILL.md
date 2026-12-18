---
name: thesis-proposal-craft
description: >-
  General-purpose engineering thesis proposal & academic report crafting skill:
  eliminating English translationese and AI clichés in Chinese academic prose,
  clarifying domain concepts for non-specialist reviewers, structuring proposal chapters
  (methods vs. technical route vs. experiments vs. literature review), producing
  publication-grade engineering schematics/Visio flowcharts, and performing lossless
  Word (.docx) formatting audits and batch fixes.
  Use when writing, polishing, or reviewing a Chinese engineering thesis proposal
  (开题报告/中期报告/学位论文论证报告), removing stiff/AI-like phrasing, improving
  flowchart interconnections, drawing technical diagrams, or fixing Word formatting.
---

# 工科研究生开题报告写作润色与工程绘图技能（Thesis Proposal Craft）

面向全体工科研究生的通用开题报告打磨与工程制图工作流。核心解决四类高频痛点：**① 英文直译腔、大模型 AI 味与跨领域黑话生硬；② 外行评审被未定义术语与裸概念卡住；③ 研究方法/技术路线/实验方案分工错位、流程图呈“平行烟囱”缺少闭环联系；④ Word `.docx` 批量修改破坏上标引用、公式或排版格式**。

> 按需加载参考手册（Progressive Disclosure）：
> - 去翻译腔、去 AI 味、去黑话与清晰度精修全书：[de-translationese-and-style.md](./references/de-translationese-and-style.md)
> - 全章节分工边界、篇幅配比与三遍终审自检法：[structure-and-review.md](./references/structure-and-review.md)
> - 科研示意图/Visio 自动化绘图与 Word OOXML 无损编辑指南：[diagrams-and-docx.md](./references/diagrams-and-docx.md)
> - 零依赖 Word 自动体检脚本：[audit_docx.py](./scripts/audit_docx.py)

---

## 一、五步标准工作流

1. **安全备份与基线自动体检**
   - 严禁直接覆盖原文件。先核对目标 `.docx` / `.vsdx` 最新修改时间并完整备份原件。
   - 对 `.docx` 先运行零依赖自动体检脚本获取客观基线：
     ```bash
     python scripts/audit_docx.py "<path/to/proposal.docx>"
     ```
   - 若用户要求“全面检查”，先输出分优先级问题清单（高优先级逻辑/图文错误 → 格式排版问题 → 翻译腔/AI 腔/拗口句对照表），经用户确认后再落盘修改。

2. **外行评委视角：概念前置与章节边界校准**
   - 对照 [structure-and-review.md](./references/structure-and-review.md) 检查：
     - **概念前置**：是否在开篇“课题来源”配总览图一次性讲清全部物理实体与高频术语，避免“研究目标”中突兀堆砌数字量词；
     - **裸概念必限定**：全篇禁止裸写易歧义多义词（如 `耦合`、`解耦`、`三维耦合仿真`），首次出现须界定物理对象并撇清混淆概念；
     - **章节不写串**：`研究方法` 写方法论（不塞公式推导和细枝末节），`技术路线` 放步骤与核心公式，`实验方案` 讲真实台架与接线逻辑，`工作积累` 用量化参数+实证图说话，`文献综述` 保持专题并行+独立总结节与合规字数。

3. **语言去翻译腔与去 AI 味深度精修**
   - 对照 [de-translationese-and-style.md](./references/de-translationese-and-style.md) 执行 6 维语言清洗：
     1. 破除英文被动语态与无灵主语（化被动为主动/无主句）；
     2. 删减空壳动词（`进行/实现/开展/予以`），名词回动词、化静为动；
     3. 拆分超过 20 字的多层“的”字前置定语与超过 35 字无停顿长句；
     4. 清理跨领域黑话（如机械语境滥用 `复用`、`赋能`）与抽象拼凑词（`传感结构/测量单元/安装段/构型`），直说具体硬件与物理动作；
     5. 清除 AI 模板套话（`在……快速发展的背景下`、`值得注意的是`、`有机结合`、空洞三连排比），替换为量化指标与工程约束；
     6. 辨析近义词（`同步` vs `同时`、`作差` vs `做差`、`共用` vs `共同`）并统一全文术语与中英混排/单位空格。

4. **高质量工程示意图与闭环流程图绘制**
   - 严禁直接将模糊的 AI 生成带字框图嵌入正式文档。
   - 按 [diagrams-and-docx.md](./references/diagrams-and-docx.md) 选型绘制：
     - **框图/技术路线图/实验接线图**：优先通过本机 **Visio COM 自动化**生成原生可编辑 `.vsdx` 并以 **300 DPI** 独立框选导出 PNG（或输出标准矢量 SVG）；
     - **机械剖视图/原理示意图**：采用代码化矢量绘图（PowerShell GDI+ @ 300 DPI 或 Python Matplotlib/SVG）；
     - **内在联系铁律**：实线 = 正向参数/模型传递，虚线 = 实验/仿真反向校核闭环；互斥分时接线画清晰切换节点；走线避字、白底遮线、竖排逐字换行、框内严控两行不溢边；
     - **强制目视验收**：每张导出图必须经 `read_file` 逐像素核查无溢边、无压线、且顶栏题目与最新表头课题名称一致后方可交付。

5. **Word `.docx` 无损批量写回与闭环验证**
   - 严格采用 `xml.dom.minidom` + 跨 `<w:r>` 局部替换，保护全部上标参考文献、公式 `<m:oMath>` 与原版式；插入图片须内联声明 `xmlns:a`/`xmlns:pic` 并保证 `rId` 与 `wp:docPr id` 全局唯一。
   - 写回后**必须复跑** `scripts/audit_docx.py` 并核验全部终检门禁。

---

## 二、交付前终检门禁（Validation Gate）

- [ ] **结构无损**：全部 XML/.rels 双解析无错；根 `<w:document>` 属性保留；三节页码（封面无页码、正文第 1 页起、签名页无页码）与大表格 `keepNext` 正常。
- [ ] **图文一致**：图/表/公式编号连续且正文引用全覆盖；每张图标题与最新课题名称、最新正文增删 100% 同步；所有嵌入媒体有效且无比例变形。
- [ ] **文献与排版洁净**：正文引用 100% 上标；文末列表 0 上标且按 GB/T 7714 在 `[n]` 后加空格；正文统一字体与固定行距；0 处 NBSP/零宽字符；SI 单位空格统一；数学变量斜体/下标规范；文献综述字数合规。
- [ ] **语言零雷区**：无翻译腔、AI 套话、裸概念与重复赘词；目标文件若被桌面软件占用，另存新版本保留原件，并提醒用户在 Word 导出 PDF 前按 `Ctrl+A` → `F9` 刷新页眉总页数域。
