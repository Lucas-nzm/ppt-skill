---
name: making-presentations
description: 制作 PowerPoint 演示文稿（.pptx）。接收用户提供的主题或大纲，自动规划幻灯片结构，调用 python-pptx 脚本生成可直接打开的 PPT 文件。内置商务、科技、简约三种哑光配色模板。当用户提到"做PPT"、"生成PPT"、"制作演示文稿"、"幻灯片"、"powerpoint"、"ppt"时触发。
---

# Making Presentations - PPT 制作 Skill

## 工作流程

### Step 1: 理解需求

如果用户只给了主题（如"帮我做个关于 AI 的 PPT"），先快速明确：
- **主题和页数**: 什么主题？大概需要几页？
- **风格**: 商务风 / 科技风 / 简约风？（默认商务风）
- **特殊要求**: 是否需要双栏对比页？是否要备注？

如果用户已给出详细大纲，直接进入生成阶段。

### Step 2: 规划结构

根据需求设计幻灯片结构，每页指定类型和内容。

**可用幻灯片类型**（详见 `references/templates.md`）:

| 类型 | 用途 |
|------|------|
| `title` | 封面（标题、副标题、作者） |
| `section` | 章节分隔页 |
| `content` | 正文（标题 + 要点列表，支持 flow_steps 流程图） |
| `two_column` | 双栏对比 |
| `end` | 结尾 / 致谢 |

**流程图支持**: `content` 类型支持 `flow_steps` 字段，传递步骤列表自动在页面底部生成水平流程图。适合有序步骤、流程示意、操作链路等场景。

### Step 3: 生成 PPT

将规划的结构转为 JSON，调用脚本生成 `.pptx`：

```python
# 构造 JSON 并传给脚本
json_data = {
    "template": "business|tech|minimal",
    "title": "...",
    "author": "...",
    "slides": [
        {"type": "title", "title": "...", "subtitle": "..."},
        {"type": "content", "title": "...", "bullets": ["...", "..."],
         "flow_steps": ["Step A", "Step B", "Step C"]},  # 可选流程图
        {"type": "two_column", "title": "...",
         "left_header": "...", "left": ["..."],
         "right_header": "...", "right": ["..."]},
        {"type": "end", "title": "谢谢！", "contact": "..."}
    ]
}
```

用 Bash 执行：

```bash
echo '<json>' | python scripts/generate_pptx.py
```

或保存到临时文件再传入。确保输出路径放在当前工作目录。

> **⚠️ 在本用户环境下**：Windows Store 的 `python` 命令会被权限策略拦截。需使用 `D:\Python312\python.exe` 来执行脚本。

### Step 4: 交付

告知用户文件已生成，附上绝对路径。提醒可通过双栏类型、备注等功能调整。

## 关键设计原则

1. **内容优先**: 内容准确、逻辑清晰比美观更重要。用户注重内容质量。
2. **简约风格**: 所有幻灯片使用哑光纯色，无渐变、无反光、无光泽效果。
3. **16:9 宽屏**: 默认 13.333" x 7.5" 宽屏比例。
4. **模板切换**: 用户可随时切换三种风格，重新生成即可。

## 执行提示

- 脚本路径相对于 SKILL.md 同级的 `scripts/` 目录。用 `os.path.dirname(__file__)` 或运行时确定 SKILL.md 所在目录来定位脚本。
- 如果用户只说了主题没有具体内容，Claude 根据主题自动生成合理的 PPT 内容。
