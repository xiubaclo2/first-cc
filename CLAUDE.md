# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## 项目概述

这是一个 AI 趋势报告 PPT 生成项目，包含 Markdown 报告内容和两个 Python 脚本用于生成 PowerPoint 演示文稿。

## 常用命令

### 运行脚本生成 PPT
```bash
# 基础版本
python generate_ppt.py

# 美化版本（推荐）
python generate_ai_report_ppt.py
```

### 安装依赖
```bash
pip install python-pptx
```

## 代码架构

### 文件结构
- `generate_ppt.py` - 基础版 PPT 生成脚本，使用简单的配色方案和基本布局
- `generate_ai_report_ppt.py` - 美化版脚本，包含渐变背景、装饰元素、卡片式布局等高级设计
- `2026年AI发展趋势报告.md` - 报告内容源文件，7章节结构涵盖技术突破、应用场景、行业影响、监管政策、市场投资、未来展望

### PPT 生成模式

两个脚本采用相似的生成模式：
1. **slide_layouts[6]** - 使用空白布局，完全自定义设计
2. **函数式设计** - `add_title_slide()`, `add_content_slide()`, `add_table_slide()`, `add_section_slide()` 等模块化函数
3. **硬编码路径** - 输出路径固定为 `D:/first-cc/2026年AI发展趋势报告.pptx`

### 美化版设计元素
- 配色方案：科技蓝 + 渐变紫 (`NAVY`, `PRIMARY`, `CYAN`, `PURPLE`)
- 渐变填充函数 `_gradient_fill()` 用于背景和装饰
- 角落装饰圆 `_add_decor_circles()` 营造科技感
- 卡片式要点列表 `_add_bullet_items()` 替代传统 bullet
- 页脚包含报告名 + 页码

## 修改注意事项

- 修改输出路径需同时更新脚本末尾的 `output_path` 变量
- 美化版的幻灯片尺寸：`13.333" × 7.5"` (16:9 宽屏)
- 表格使用交替行背景色增强可读性
- 内容页使用 `_slide_counter` 自动追踪页码