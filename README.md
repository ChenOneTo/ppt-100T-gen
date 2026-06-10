# ppt-100T-gen

一个 Claude Code Skill：基于内置中文 PPT 模板，按用户选定的设计风格**复用模板页面 + 原位替换文字**，自动生成保留原始设计/配色/图形的成品 `.pptx`。

> 核心理念：模板是高度设计化的成品页，生成时**不从空白重排版面**，而是挑选合适的现成页、替换文字、删除多余页，从而最大程度保留模板的视觉效果。

## 功能特性

- **按风格选模板**：内置 14 套模板，覆盖科技 / 商务 / 简约 / 清新 / 创意等风格，含融资计划书、工作总结、公司简介、述职报告、团队培训等场景。
- **对话式生成**：用户在对话中自然描述主题与内容要点，由 Claude 整理后映射到模板页面。
- **原位替换文字**：保留每个文本框的字体 / 字号 / 颜色，逐段替换并清除多余占位段落（不残留「点击输入标题」等占位文字）。
- **内容自适应排版**：
  - 强制开启自动换行，长文本在框内换行而非横向溢出；
  - 按「文本量 vs 文本框尺寸」自动等比缩小字号（保留同框内标题/正文的相对大小），单行短文本不缩；
  - 末了设为 PowerPoint 原生「溢出时缩小文字」兜底。

## 目录结构

```
ppt-100T-gen/
├── SKILL.md                  # Skill 说明与对话工作流（Claude 读取并执行）
├── assets/
│   ├── manifest.json         # 模板目录：风格标签 / 配色 / 适用场景 / 页数
│   └── templates/            # 14 个 .pptx 模板
└── scripts/
    ├── inspect_template.py   # 导出模板每页每个 shape 的结构（id/位置/字号/文本）为 JSON
    └── build.py              # 按 build_spec 生成成品（删页 + 原位替换文本 + 自适应排版）
```

## 安装

把整个目录放到 Claude Code 的 skills 目录：

- 用户级：`~/.claude/skills/ppt-100T-gen/`
- 或项目级：`<项目>/.claude/skills/ppt-100T-gen/`

依赖：`python` + [`python-pptx`](https://python-pptx.readthedocs.io/)（`pip install python-pptx`）。

## 使用

在 Claude Code 中直接说「帮我做个 PPT / 按某模板做融资计划书 / 工作总结」即可触发。流程：

1. Skill 读取 `manifest.json`，按场景推荐 2–4 个模板供选择；
2. 用户口述主题与各部分要点；
3. Skill 用 `inspect_template.py` 读取模板结构，把内容映射成 `build_spec.json`；
4. 用 `build.py` 生成 `<主题>.pptx`。

也可手动调用脚本：

```bash
# 1) 查看模板结构
python scripts/inspect_template.py "assets/templates/科技风创业融资计划书PPT模板.pptx" --out struct.json

# 2) 编写 build_spec.json 后生成成品
python scripts/build.py --template "assets/templates/科技风创业融资计划书PPT模板.pptx" \
  --spec spec.json --out 输出.pptx
```

`build_spec.json` 结构：

```json
{
  "autofit": true,
  "min_font_pt": 9,
  "keep_slides": [0, 1, 4, 7, 23],
  "replacements": {
    "0": [
      { "shape_id": 20, "text": "新标题" },
      { "shape_id": 24, "text": "副标题" }
    ]
  }
}
```

- `keep_slides`：保留的原始页索引（0 起）；输出顺序 = 原始顺序中被保留的页。
- `replacements`：键为原始页索引，值为该页要替换的 `{shape_id, text}` 列表；多行文本用 `\n`。
- `autofit` / `min_font_pt`：自动排版开关与缩字下限（默认即最佳）。

## 已知限制

- 输出页顺序按原始页顺序，不重排页面；
- 图表页保留模板示例数据，不自动改图表数值；
- 脚本不可命名为 `inspect.py`（会遮蔽 Python 标准库导致 lxml 导入失败）。

## 模板版权声明

`assets/templates/` 下的 14 个 PPT 模板**来源于「优品PPT」（https://www.ypppt.com）**，版权归原作者及优品PPT 所有，本仓库仅作为 Skill 的演示素材收录，**仅供个人学习与研究使用，请勿用于商业用途**。如需商用请前往优品PPT 获取授权。若版权方认为不妥，请提 issue，我会立即移除。

## License

本仓库的**代码部分**（`SKILL.md`、`scripts/`、`manifest.json`）采用 MIT License，详见 [LICENSE](./LICENSE)。
模板文件不在 MIT 授权范围内，版权见上文「模板版权声明」。
