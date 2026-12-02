# fesilent-research-ppt

个人科研组会、学术文献/综述精读与技术方案答辩 PPT 制作技能（Agent Skill）。

## 核心规范
- **一页一结论，图文并茂**：16:9 极简平涂蓝灰白（默认主色 `#316886`，备选深墨绿/深藏青），页底一句灰色结论条，详述放进约 300 字/页的口播备注讲稿，不用分层项目符号。
- **字体与字号**：中文统一 **微软雅黑（Microsoft YaHei）**，英文/数字统一 **Arial**；所有可见文字与原生 OMML 公式均为整数磅值且 `≥ 18 pt`。
- **图片四铁律**：优先原稿/论文原图或经核验的高清公开实拍（禁用程序简笔画充当实景）；**全篇图片零重复**；**图片来源仅在回复清单中说明、不印在 PPT 页面内**；同页并排/上下多图严格统一尺寸比例。
- **页脚与科研真实性**：页脚默认仅留右下角页码、不放机构/实验室 Logo；坚持数据清单核对、不覆盖原稿、不恢复删页、预览与字体回退如实披露。

## 目录结构

```text
fesilent-research-ppt/
├── SKILL.md                       # Skill 主规范与工作流
├── README.md                      # 说明文档
├── references/
│   ├── style-guide.md             # 视觉版式、色值与组件规范
│   └── quality-checklist.md       # 交付质量验收清单
└── scripts/
    ├── ppt_kit.py                 # 通用 PPTX 构造库（OMML、cover 等大裁图、论文图框、去重守卫）
    ├── pdf_fig_extractor.py       # PyMuPDF 300 DPI 论文原图定位与去白边提取
    ├── audit_pptx.py              # 自动化合规门禁（字体/字号/去重/无出处/页脚/XML）
    └── render_preview.py          # 全页静态渲染联系表与文本框溢出自动检测
```

## 快速安装

```bash
git clone https://github.com/id399-dzx/fesilent-research-ppt.git ~/.gemini/config/skills/fesilent-research-ppt
```

## 工具脚本用法（需 `uv`）

```bash
# 1. 检出论文 PDF 中的原图坐标
uv run --with pymupdf --with pillow python3 scripts/pdf_fig_extractor.py inspect paper.pdf

# 2. 对成品 PPTX 执行自动化合规审计
uv run --with python-pptx --with lxml python3 scripts/audit_pptx.py output.pptx

# 3. 渲染全页预览联系表并检查文本框溢出
uv run --with python-pptx --with lxml --with pillow python3 scripts/render_preview.py output.pptx ./preview
```

## 致谢
本技能的科研组会方法论、视觉基线与真实性防线致谢并演化自开源项目 [`CoraEJones/research_ppt_skill`](https://github.com/CoraEJones/research_ppt_skill)。
