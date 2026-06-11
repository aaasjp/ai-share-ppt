---
name: ppt
description: 创建和编辑PPT演示文稿
tools:
  - name: create_ppt
    description: 使用python-pptx库创建PPT
    parameters:
      - name: title
        type: string
        required: true
      - name: slides
        type: array
        required: true
  - name: edit_ppt
    description: 编辑现有PPT文件
    parameters:
      - name: file_path
        type: string
        required: true
---

# PPT 技能

用于创建和编辑PowerPoint演示文稿。

## 核心模式

### 读取PPT内容
```python
from pptx import Presentation

prs = Presentation('input.pptx')
for slide in prs.slides:
    for shape in slide.shapes:
        if hasattr(shape, 'text'):
            print(shape.text)
```

### 创建PPT
```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RgbColor

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])  # 空白布局

# 添加标题
title_box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
title_frame = title_box.text_frame
title_frame.text = "标题"
title_para = title_frame.paragraphs[0]
title_para.font.size = Pt(44)
title_para.font.bold = True

# 添加内容
content_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(5))
content_frame = content_box.text_frame
p = content_frame.paragraphs[0]
p.text = "内容"
p.level = 0

prs.save('output.pptx')
```

## 常用布局

| 索引 | 布局名称 |
|------|---------|
| 0 | 标题幻灯片 |
| 1 | 标题和内容 |
| 5 | 空白 |
| 6 | 仅标题 |

## 样式设置

```python
# 字体
para.font.size = Pt(14)  # 14pt
para.font.bold = True
para.font.name = 'Microsoft YaHei'

# 颜色
from pptx.dml.color import RgbColor
shape.fill.solid()
shape.fill.fore_color.rgb = RgbColor(255, 0, 0)

# 位置和大小
from pptx.util import Inches, Emu
left = Inches(1)
top = Inches(2)
width = Inches(6)
height = Inches(3)
```