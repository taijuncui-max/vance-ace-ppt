# Vance王牌PPT

提案型 / 方案类 PPT 的全流程 Skill：**报价 → 文字确认单 → 页面骨架 → 设计系统 → python-pptx 逐页重建 → 渲染回看 → 交付 pptx + pdf**。

视觉默认「苹果发布会式」：柔和渐变底（非纯白）、全篇苹方-简、单一橙色只用于数据强调、图片一律圆角大图、大留白。

> 作者：Gavin Van（[@taijuncui-max](https://github.com/taijuncui-max)）· MIT License · © 2026

## 示例成品

用本 Skill 产出的 23 页提案（16:9）：封面、导示页、章节页、案例页、能力线、流程页、数据面板、时间轴、尾页均为本设计系统的默认视觉。

👉 **[查看示例 PDF](examples/世界的武隆-2027合作计划方案-v2.pdf)**

## 安装

```bash
git clone https://github.com/taijuncui-max/vance-ace-ppt.git \
  ~/.your-agent/skills/vance-ace-ppt
pip install -r vance-ace-ppt/requirements.txt
```

把整个目录放进你的 Skill 目录（需保持 `SKILL.md` 在根），Agent 读到 frontmatter（`name: vance-ace-ppt`）即会按需加载。

## 快速上手

```python
import ppt_kit as K
K.configure(src="base.pptx", out="out.pptx", assets="assets/")
K.rebuild("base.pptx", "out.pptx", {3: build_page3}, pages=[3])
```

## 目录

| 文件 | 内容 |
|---|---|
| `SKILL.md` | 六段法主体 + 改版轮 + 四条铁律 |
| `references/workflow-0to1.md` | 提问清单、文字确认单模板、页码分配逻辑 |
| `references/design-system.md` | 画布、渐变底、色板、字号、圆角、栅格坐标 |
| `references/page-cookbook.md` | 12 种高频页面版式 |
| `references/qa-checklist.md` | 逐页 QA 清单 + 7 个必踩的坑 |
| `scripts/ppt_kit.py` | python-pptx 设计库（渐变底 / 圆角图 / 柔阴影 / 全局字体 / 整页重建） |
| `scripts/render_qa.sh` | macOS Keynote → PDF → PNG 渲染回看 |
| `scripts/unify_font.py` | 整份 pptx 全局字体替换（PingFang SC） |
| `examples/` | 示例成品 PDF |

## 依赖

- Python 3 + `python-pptx` + `Pillow`（见 `requirements.txt`）
- 渲染回看（可选）：macOS Keynote + `pymupdf`

## 适用场景

- 给甲方 / 集团 / 品牌做方案提报、招商方案、合作计划
- 给已有 pptx 做整页重设计（换底色、统一字体、数据强调、圆角图）
- 把在线幻灯片换成可编辑本地 pptx 并逐页 QA

## 作者与授权

- 作者：Gavin Van（[@taijuncui-max](https://github.com/taijuncui-max)）
- 版权：© 2026 taijuncui-max
- 协议：[MIT](LICENSE) —— 可自由使用、修改、商用，保留版权声明即可
