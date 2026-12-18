# 工科开题报告精修与绘图助手（Thesis Proposal Craft）

<p align="left">
  <img src="https://img.shields.io/badge/Agent_Skill-Antigravity_%7C_Claude_Code_%7C_Codex_%7C_Cursor-2563EB" alt="Agent Skill" />
  <img src="https://img.shields.io/badge/Python-3.8%2B_%E9%9B%B6%E4%BE%9D%E8%B5%96-16A34A" alt="Python Zero Dependency" />
  <img src="https://img.shields.io/badge/%E5%B7%A5%E7%A8%8B%E7%BB%98%E5%9B%BE-Visio_300DPI_%7C_GDI%2B-D97706" alt="300 DPI Diagrams" />
  <img src="https://img.shields.io/badge/License-MIT-64748B" alt="MIT License" />
</p>

> **专治英文翻译腔 × 一眼 AI 味 × 流程图“平行烟囱” × Word 排版崩坏｜全工科研究生通用开源 Agent Skill**
>
> 面向机械、控制、自动化、电气、仪器、电子、计算机、材料、航空航天等全体工科研究生，沉淀自多轮导师严审实战，覆盖**中文学术去翻译腔与去 AI 味、外行评委视角去歧义、章节结构重构、Visio 300 DPI 自动画闭环流程图、以及 Word（`.docx`）无损格式终检**全流程。

---

## 核心解决什么问题？

工科研究生在写中文开题报告时，通常因为阅读了大量英文 SCI 文献或借助大模型起草，极易陷入以下被导师痛批的坑：

| 常见痛点 | 典型反面示例 | 本 Skill 的系统解法 |
| :--- | :--- | :--- |
| **英文翻译腔重** | `一种补偿方法被提出，两端温差极易被测量为轴向位移；采用基于同一三轴位移台经校准微分头基准的双接线实验校核方法。` | 破除被动语态与无灵主语；删减空壳动词；拆分 >20 字超长前置定语为自然中文流水句 |
| **大模型 AI 味浓** | `在当今快速发展的背景下，本课题有机结合解析与仿真，显著提升精度，具有重要的理论意义和广阔的工程应用前景。` | 清除空洞起手式、虚假三连排比与复读连接词，替换为具体物理量、误差界限与实测约束 |
| **黑话乱借 & 裸概念** | 机械论文乱写 `复用传感结构`、`读出电路`、`安装包络`；满篇孤立的 `耦合补偿`、`三维耦合仿真` 却不写是什么耦合 | 建立跨工科黑话与直译替换词典；强制开篇图文前置定义核心实体，全篇为裸概念补齐物理限定词 |
| **章节定位写反** | 把“研究方法”写成具体推导步骤和实验细节，塞满公式与图片；“工作积累”空喊口号 | 明确区分方法论（研究方法）与实施步骤（技术路线），规范各章节篇幅、量化证据与配图标准 |
| **流程图成“平行烟囱”** | 技术路线图几列孤立向下，模块间无数据流与实验反馈；直接塞低清 AI 生成框图且逻辑画错 | 规范实线正向传递 + 虚线闭环校核的对称构图；提供 **Visio COM 自动化 (300 DPI)** 与 **代码化原理图** 完整范式 |
| **改 Word 崩格式** | 批量改字冲掉上标 `[1]` 参考文献、拉坏 XML 命名空间、图号漏改、行距 17pt/18pt 混用、大表格表头隔页 | 提供零依赖 Python 体检脚本 `audit_docx.py` 及 `minidom` 跨 Run 无损编辑、三节独立页码与终检门禁 |

---

## 目录结构

```text
thesis-proposal-craft/
├── SKILL.md                                  # 主技能入口（YAML frontmatter + 五步工作流 + 终检门禁）
├── README.md                                 # 项目说明文档
├── LICENSE                                   # MIT 开源协议
├── assets/
│   └── wechat-reward.jpg                     # 作者微信赞赏码
├── references/                               # 按需加载的模块化参考手册（Progressive Disclosure）
│   ├── de-translationese-and-style.md        # 通用去翻译腔、去 AI 味、去黑话与中文清晰度精修全书
│   ├── structure-and-review.md               # 开题报告全章节分工边界与三遍终审自检法
│   └── diagrams-and-docx.md                  # 科研示意图/Visio COM 绘图规范与 Word OOXML 无损编辑指南
└── scripts/
    └── audit_docx.py                         # 纯 Python 标准库（零第三方依赖）Word 开题报告自动体检脚本
```

---

## 快速安装（兼容主流 Agent 平台）

克隆本仓库（或点击右上角 `Code → Download ZIP`），将 `thesis-proposal-craft` 文件夹放入你所用 Agent 的技能目录即可生效：

```bash
git clone https://github.com/qiwangmeiyidu-lgtm/thesis-proposal-craft.git
```

- **Google Antigravity（全局）**：`~/.gemini/antigravity/skills/thesis-proposal-craft/`
- **项目级工作区（通用 `.agents` 规范）**：`<your-repo>/.agents/skills/thesis-proposal-craft/`
- **Claude Code / Codex / Cursor 等**：复制到对应全局或项目 `skills/` 目录即可自动识别 `SKILL.md`。

---

## 使用示例

### 1. 直接独立运行 Word 体检脚本（零依赖，仅需 Python 3）
```bash
python scripts/audit_docx.py "path/to/开题报告.docx"
```
自动检查：XML/分节完整性、图/表/公式编号连续性与交叉引用、参考文献上标与 GB/T 7714 空格、正文行距/字体/颜色一致性、NBSP/零宽占位符、SI 单位空格、常见翻译腔/AI 腔/黑话/超长中文无停顿子句以及文献综述精确字数。

### 2. 在对话中触发 Agent 使用本技能
- **全文语言去翻译腔与去 AI 味**：`请使用 thesis-proposal-craft 帮我检查这份开题报告里的翻译腔、AI 味、生硬黑话和外行看不懂的术语，先列修改对照表。`
- **章节结构重构**：`请对照开题报告章节分工边界，帮我把“研究方法”和“技术路线”重新理顺，并压缩文献综述至 6500 字左右。`
- **技术路线图 / 实验架构图升级**：`请帮我诊断这张技术路线图缺少哪些内在联系箭头，并用 Visio COM 自动化补全实线数据流与虚线闭环后导出 300 DPI 高清图。`
- **提交前终审体检**：`请跑一下 audit_docx.py 全面检查我的开题报告格式、图号、上标、行距和拗口句子。`

---

## 支持与赞赏（Support）

如果这套 Skill 帮你的开题报告或学位论文顺利过关、少挨了几次导师批，欢迎点一个免费的 **Star ⭐** 支持一下！也欢迎扫码请作者喝杯咖啡 ☕：

<details>
<summary>☕ 点击展开微信赞赏码（请作者喝杯咖啡）</summary>
<br>
<p align="center">
  <img src="./assets/wechat-reward.jpg" alt="待明月的微信赞赏码" width="260" />
</p>
<p align="center">感谢你的鼓励与支持，祝科研顺利、答辩一次通过！</p>
</details>

---

## License

[MIT License](./LICENSE) — 欢迎自由使用、修改与提交 Pull Request 扩充更多工科方向的去翻译腔案例与绘图模板！
