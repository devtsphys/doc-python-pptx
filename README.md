# Python-pptx Complete Reference Guide

## Installation

```bash
pip install python-pptx
```

## Quick Start

```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

# Create or open presentation
prs = Presentation()  # New presentation
prs = Presentation('existing.pptx')  # Open existing
```

-----

## Core Objects Hierarchy

```
Presentation
├── slide_layouts (from slide_master)
├── slides
│   ├── Slide
│   │   ├── shapes
│   │   │   ├── Shape (title, content, etc.)
│   │   │   ├── Picture
│   │   │   ├── Table
│   │   │   ├── GraphicFrame (charts)
│   │   │   └── Connector
│   │   ├── slide_layout
│   │   └── placeholders
│   └── notes_slide
└── slide_width / slide_height
```

-----

## 1. PRESENTATION METHODS

|Method/Property      |Description               |Example                              |
|---------------------|--------------------------|-------------------------------------|
|`Presentation()`     |Create new presentation   |`prs = Presentation()`               |
|`Presentation(path)` |Open existing presentation|`prs = Presentation('file.pptx')`    |
|`prs.save(filename)` |Save presentation         |`prs.save('output.pptx')`            |
|`prs.slides`         |Access slides collection  |`slides = prs.slides`                |
|`prs.slide_layouts`  |Access slide layouts      |`layouts = prs.slide_layouts`        |
|`prs.slide_master`   |Access slide master       |`master = prs.slide_master`          |
|`prs.slide_width`    |Get/set slide width       |`width = prs.slide_width`            |
|`prs.slide_height`   |Get/set slide height      |`height = prs.slide_height`          |
|`prs.core_properties`|Access document properties|`prs.core_properties.author = "Name"`|

### Example: Basic Presentation Setup

```python
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)
prs.core_properties.title = "My Presentation"
prs.core_properties.author = "John Doe"
prs.core_properties.comments = "Created with python-pptx"
```

-----

## 2. SLIDE METHODS

|Method/Property           |Description              |Example                               |
|--------------------------|-------------------------|--------------------------------------|
|`slides.add_slide(layout)`|Add new slide with layout|`slide = prs.slides.add_slide(layout)`|
|`slide.shapes`            |Access shapes collection |`shapes = slide.shapes`               |
|`slide.placeholders`      |Access placeholders      |`title = slide.placeholders[0]`       |
|`slide.slide_layout`      |Get slide layout         |`layout = slide.slide_layout`         |
|`slide.notes_slide`       |Access notes slide       |`notes = slide.notes_slide`           |
|`slide.background`        |Access background        |`slide.background.fill.solid()`       |
|`len(prs.slides)`         |Count slides             |`count = len(prs.slides)`             |

### Example: Adding Slides

```python
# Get layout (0=title, 1=title+content, 5=blank, 6=content)
title_layout = prs.slide_layouts[0]
content_layout = prs.slide_layouts[1]
blank_layout = prs.slide_layouts[6]

# Add slides
title_slide = prs.slides.add_slide(title_layout)
content_slide = prs.slides.add_slide(content_layout)
blank_slide = prs.slides.add_slide(blank_layout)
```

-----

## 3. SHAPES METHODS

|Method/Property                                                       |Description       |Example                                                                            |
|----------------------------------------------------------------------|------------------|-----------------------------------------------------------------------------------|
|`shapes.add_textbox(left, top, width, height)`                        |Add text box      |`shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))`                   |
|`shapes.add_shape(shape_type, left, top, width, height)`              |Add shape         |`shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))`|
|`shapes.add_picture(image_file, left, top, width, height)`            |Add image         |`shapes.add_picture('img.png', Inches(1), Inches(1))`                              |
|`shapes.add_table(rows, cols, left, top, width, height)`              |Add table         |`shapes.add_table(3, 4, Inches(1), Inches(2), Inches(6), Inches(2))`               |
|`shapes.add_chart(chart_type, left, top, width, height, chart_data)`  |Add chart         |`shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, ...)`                            |
|`shapes.add_connector(connector_type, begin_x, begin_y, end_x, end_y)`|Add connector line|`shapes.add_connector(MSO_CONNECTOR.STRAIGHT, ...)`                                |
|`shapes.title`                                                        |Access title shape|`title = slide.shapes.title`                                                       |
|`shape.name`                                                          |Get/set shape name|`shape.name = "MyShape"`                                                           |
|`shape.shape_type`                                                    |Get shape type    |`if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:`                                   |

### Example: Adding Various Shapes

```python
shapes = slide.shapes

# Add text box
txBox = shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
tf = txBox.text_frame
tf.text = "Text Box Content"

# Add rectangle
rect = shapes.add_shape(
    MSO_SHAPE.RECTANGLE,
    Inches(1), Inches(3), Inches(2), Inches(1)
)
rect.text = "Rectangle with text"

# Add rounded rectangle
rounded = shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(4), Inches(3), Inches(2), Inches(1)
)

# Add circle
circle = shapes.add_shape(
    MSO_SHAPE.OVAL,
    Inches(7), Inches(1), Inches(1.5), Inches(1.5)
)
```

-----

## 4. TEXT & TEXT FRAME METHODS

|Method/Property             |Description        |Example                                 |
|----------------------------|-------------------|----------------------------------------|
|`shape.text`                |Get/set simple text|`shape.text = "Hello"`                  |
|`shape.text_frame`          |Access text frame  |`tf = shape.text_frame`                 |
|`text_frame.text`           |Get/set text       |`tf.text = "Content"`                   |
|`text_frame.clear()`        |Clear all text     |`tf.clear()`                            |
|`text_frame.paragraphs`     |Access paragraphs  |`p = tf.paragraphs[0]`                  |
|`text_frame.add_paragraph()`|Add new paragraph  |`p = tf.add_paragraph()`                |
|`text_frame.word_wrap`      |Enable word wrap   |`tf.word_wrap = True`                   |
|`text_frame.margin_left`    |Set left margin    |`tf.margin_left = Inches(0.1)`          |
|`text_frame.margin_right`   |Set right margin   |`tf.margin_right = Inches(0.1)`         |
|`text_frame.margin_top`     |Set top margin     |`tf.margin_top = Inches(0.1)`           |
|`text_frame.margin_bottom`  |Set bottom margin  |`tf.margin_bottom = Inches(0.1)`        |
|`text_frame.vertical_anchor`|Vertical alignment |`tf.vertical_anchor = MSO_ANCHOR.MIDDLE`|

### Example: Working with Text

```python
# Access text frame
tf = shape.text_frame
tf.clear()  # Clear existing text

# Set margins
tf.margin_left = Inches(0.1)
tf.margin_top = Inches(0.1)

# First paragraph
p = tf.paragraphs[0]
p.text = "First line"
p.level = 0  # Indent level

# Add more paragraphs
p = tf.add_paragraph()
p.text = "Second line"
p.level = 1  # Indented

# Vertical alignment
tf.vertical_anchor = MSO_ANCHOR.TOP  # TOP, MIDDLE, BOTTOM
tf.word_wrap = True
```

-----

## 5. PARAGRAPH METHODS

|Method/Property         |Description           |Example                        |
|------------------------|----------------------|-------------------------------|
|`paragraph.text`        |Get/set paragraph text|`p.text = "Text"`              |
|`paragraph.runs`        |Access text runs      |`run = p.runs[0]`              |
|`paragraph.add_run()`   |Add text run          |`run = p.add_run()`            |
|`paragraph.alignment`   |Set alignment         |`p.alignment = PP_ALIGN.CENTER`|
|`paragraph.level`       |Set indent level (0-8)|`p.level = 1`                  |
|`paragraph.line_spacing`|Set line spacing      |`p.line_spacing = 1.5`         |
|`paragraph.space_before`|Space before paragraph|`p.space_before = Pt(12)`      |
|`paragraph.space_after` |Space after paragraph |`p.space_after = Pt(12)`       |
|`paragraph.font`        |Access font properties|`p.font.size = Pt(18)`         |

### Example: Formatting Paragraphs

```python
# Add paragraph with alignment
p = tf.add_paragraph()
p.text = "Centered text"
p.alignment = PP_ALIGN.CENTER  # LEFT, CENTER, RIGHT, JUSTIFY

# Set spacing
p.line_spacing = 1.5
p.space_before = Pt(12)
p.space_after = Pt(12)

# Set indent level (bullet depth)
p.level = 0  # 0 is outermost, max is 8
```

-----

## 6. RUN (TEXT FORMATTING) METHODS

|Method/Property             |Description     |Example                                                |
|----------------------------|----------------|-------------------------------------------------------|
|`run.text`                  |Get/set run text|`run.text = "Text"`                                    |
|`run.font.name`             |Set font name   |`run.font.name = 'Arial'`                              |
|`run.font.size`             |Set font size   |`run.font.size = Pt(18)`                               |
|`run.font.bold`             |Set bold        |`run.font.bold = True`                                 |
|`run.font.italic`           |Set italic      |`run.font.italic = True`                               |
|`run.font.underline`        |Set underline   |`run.font.underline = True`                            |
|`run.font.color.rgb`        |Set RGB color   |`run.font.color.rgb = RGBColor(255, 0, 0)`             |
|`run.font.color.theme_color`|Set theme color |`run.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1`|
|`run.hyperlink.address`     |Add hyperlink   |`run.hyperlink.address = "https://example.com"`        |

### Example: Text Formatting with Runs

```python
# Create paragraph
p = tf.add_paragraph()

# Add formatted runs
run = p.add_run()
run.text = "Bold text "
run.font.bold = True
run.font.size = Pt(24)

run = p.add_run()
run.text = "Red italic text "
run.font.italic = True
run.font.color.rgb = RGBColor(255, 0, 0)

run = p.add_run()
run.text = "Hyperlink"
run.font.underline = True
run.font.color.rgb = RGBColor(0, 0, 255)
run.hyperlink.address = "https://www.example.com"
```

-----

## 7. SHAPE FORMATTING METHODS

|Method/Property            |Description             |Example                                          |
|---------------------------|------------------------|-------------------------------------------------|
|`shape.left`               |Get/set left position   |`shape.left = Inches(1)`                         |
|`shape.top`                |Get/set top position    |`shape.top = Inches(2)`                          |
|`shape.width`              |Get/set width           |`shape.width = Inches(3)`                        |
|`shape.height`             |Get/set height          |`shape.height = Inches(2)`                       |
|`shape.rotation`           |Rotate shape (degrees)  |`shape.rotation = 45.0`                          |
|`shape.fill.solid()`       |Set solid fill          |`shape.fill.solid()`                             |
|`shape.fill.background()`  |Set no fill             |`shape.fill.background()`                        |
|`shape.fill.fore_color.rgb`|Set fill color          |`shape.fill.fore_color.rgb = RGBColor(255, 0, 0)`|
|`shape.line.color.rgb`     |Set line color          |`shape.line.color.rgb = RGBColor(0, 0, 0)`       |
|`shape.line.width`         |Set line width          |`shape.line.width = Pt(2)`                       |
|`shape.line.dash_style`    |Set dash style          |`shape.line.dash_style = MSO_LINE.DASH`          |
|`shape.shadow`             |Access shadow properties|`shape.shadow.inherit = False`                   |

### Example: Shape Formatting

```python
# Create shape
shape = shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(1), Inches(1), Inches(3), Inches(2)
)

# Position and size
shape.left = Inches(1.5)
shape.top = Inches(2)
shape.width = Inches(4)
shape.height = Inches(1.5)
shape.rotation = 15.0

# Fill
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(200, 220, 255)

# Border/Line
shape.line.color.rgb = RGBColor(0, 0, 128)
shape.line.width = Pt(2.5)

# Shadow
shape.shadow.inherit = False
shape.shadow.style = MSO_SHADOW.OUTER
```

-----

## 8. PICTURE METHODS

|Method/Property                                    |Description          |Example                                                                     |
|---------------------------------------------------|---------------------|----------------------------------------------------------------------------|
|`add_picture(image_file, left, top)`               |Add image (auto-size)|`pic = shapes.add_picture('img.png', Inches(1), Inches(1))`                 |
|`add_picture(image_file, left, top, width, height)`|Add sized image      |`pic = shapes.add_picture('img.png', Inches(1), Inches(1), width=Inches(3))`|
|`picture.image`                                    |Access image object  |`img = picture.image`                                                       |
|`image.blob`                                       |Get image bytes      |`blob = picture.image.blob`                                                 |
|`image.content_type`                               |Get MIME type        |`mime = picture.image.content_type`                                         |
|`image.filename`                                   |Get original filename|`name = picture.image.filename`                                             |

### Example: Adding Images

```python
# Add image with auto-size
pic = shapes.add_picture('photo.jpg', Inches(1), Inches(1))

# Add image with specific width (maintains aspect ratio)
pic = shapes.add_picture(
    'logo.png',
    Inches(0.5), Inches(0.5),
    width=Inches(2)
)

# Add image with both dimensions
pic = shapes.add_picture(
    'banner.png',
    Inches(1), Inches(5),
    width=Inches(8), height=Inches(1.5)
)

# Get image info
img = pic.image
print(f"Type: {img.content_type}")
print(f"Filename: {img.filename}")
```

-----

## 9. TABLE METHODS

|Method/Property                                  |Description              |Example                                                                     |
|-------------------------------------------------|-------------------------|----------------------------------------------------------------------------|
|`add_table(rows, cols, left, top, width, height)`|Create table             |`table = shapes.add_table(3, 4, Inches(1), Inches(2), Inches(6), Inches(3))`|
|`table.rows`                                     |Access rows collection   |`rows = table.rows`                                                         |
|`table.columns`                                  |Access columns collection|`cols = table.columns`                                                      |
|`table.cell(row, col)`                           |Access specific cell     |`cell = table.cell(0, 0)`                                                   |
|`table.rows[i].height`                           |Set row height           |`table.rows[0].height = Inches(0.5)`                                        |
|`table.columns[i].width`                         |Set column width         |`table.columns[0].width = Inches(1.5)`                                      |
|`cell.text`                                      |Get/set cell text        |`cell.text = "Content"`                                                     |
|`cell.text_frame`                                |Access cell text frame   |`tf = cell.text_frame`                                                      |
|`cell.merge(other_cell)`                         |Merge cells              |`cell.merge(table.cell(0, 1))`                                              |
|`cell.fill.solid()`                              |Fill cell                |`cell.fill.solid()`                                                         |
|`cell.fill.fore_color.rgb`                       |Set cell color           |`cell.fill.fore_color.rgb = RGBColor(200, 200, 200)`                        |
|`cell.vertical_anchor`                           |Vertical alignment       |`cell.vertical_anchor = MSO_ANCHOR.MIDDLE`                                  |

### Example: Creating and Formatting Tables

```python
# Create table
table = shapes.add_table(
    rows=4, cols=3,
    left=Inches(1), top=Inches(2),
    width=Inches(6), height=Inches(3)
).table

# Set column widths
table.columns[0].width = Inches(2)
table.columns[1].width = Inches(2)
table.columns[2].width = Inches(2)

# Set row heights
for row in table.rows:
    row.height = Inches(0.5)

# Add header row
header_cells = table.rows[0].cells
headers = ['Name', 'Age', 'City']
for i, header in enumerate(headers):
    cell = header_cells[i]
    cell.text = header
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(51, 102, 153)
    cell.text_frame.paragraphs[0].font.bold = True
    cell.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE

# Fill data
data = [
    ['Alice', '28', 'New York'],
    ['Bob', '35', 'Los Angeles'],
    ['Charlie', '42', 'Chicago']
]

for row_idx, row_data in enumerate(data, start=1):
    for col_idx, value in enumerate(row_data):
        cell = table.cell(row_idx, col_idx)
        cell.text = value
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE

# Merge cells example
# table.cell(0, 0).merge(table.cell(0, 1))
```

-----

## 10. CHART METHODS

|Method/Property                                              |Description             |Example                                                        |
|-------------------------------------------------------------|------------------------|---------------------------------------------------------------|
|`add_chart(chart_type, left, top, width, height, chart_data)`|Add chart               |`chart = shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, ...)`|
|`chart.has_title`                                            |Enable chart title      |`chart.has_title = True`                                       |
|`chart.chart_title.text_frame`                               |Set title               |`chart.chart_title.text_frame.text = "Sales"`                  |
|`chart.has_legend`                                           |Show legend             |`chart.has_legend = True`                                      |
|`chart.legend.position`                                      |Set legend position     |`chart.legend.position = XL_LEGEND_POSITION.RIGHT`             |
|`chart.plots`                                                |Access plot collection  |`plot = chart.plots[0]`                                        |
|`chart.series`                                               |Access series collection|`series = chart.series[0]`                                     |
|`series.name`                                                |Set series name         |`series.name = "Q1 Sales"`                                     |

### Example: Creating Charts

```python
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

# Prepare chart data
chart_data = CategoryChartData()
chart_data.categories = ['Q1', 'Q2', 'Q3', 'Q4']
chart_data.add_series('Sales', (100, 150, 120, 180))
chart_data.add_series('Costs', (80, 110, 95, 130))

# Add chart
x, y, cx, cy = Inches(1), Inches(2), Inches(6), Inches(4)
chart = shapes.add_chart(
    XL_CHART_TYPE.COLUMN_CLUSTERED,
    x, y, cx, cy, chart_data
).chart

# Format chart
chart.has_title = True
chart.chart_title.text_frame.text = "Quarterly Performance"
chart.has_legend = True
chart.legend.position = XL_LEGEND_POSITION.BOTTOM

# Format series
chart.series[0].fill.solid()
chart.series[0].fill.fore_color.rgb = RGBColor(79, 129, 189)
```

-----

## 11. COMMON ENUMERATIONS

### Text Alignment (PP_ALIGN)

```python
from pptx.enum.text import PP_ALIGN

PP_ALIGN.LEFT
PP_ALIGN.CENTER
PP_ALIGN.RIGHT
PP_ALIGN.JUSTIFY
PP_ALIGN.DISTRIBUTE
```

### Vertical Anchor (MSO_ANCHOR)

```python
from pptx.enum.text import MSO_ANCHOR

MSO_ANCHOR.TOP
MSO_ANCHOR.MIDDLE
MSO_ANCHOR.BOTTOM
```

### Shapes (MSO_SHAPE)

```python
from pptx.enum.shapes import MSO_SHAPE

MSO_SHAPE.RECTANGLE
MSO_SHAPE.ROUNDED_RECTANGLE
MSO_SHAPE.OVAL
MSO_SHAPE.ISOSCELES_TRIANGLE
MSO_SHAPE.RIGHT_TRIANGLE
MSO_SHAPE.PENTAGON
MSO_SHAPE.HEXAGON
MSO_SHAPE.OCTAGON
MSO_SHAPE.STAR_5
# ... and many more
```

### Chart Types (XL_CHART_TYPE)

```python
from pptx.enum.chart import XL_CHART_TYPE

XL_CHART_TYPE.COLUMN_CLUSTERED
XL_CHART_TYPE.COLUMN_STACKED
XL_CHART_TYPE.BAR_CLUSTERED
XL_CHART_TYPE.LINE
XL_CHART_TYPE.PIE
XL_CHART_TYPE.AREA
XL_CHART_TYPE.SCATTER
XL_CHART_TYPE.DOUGHNUT
```

-----

## 12. UNITS & MEASUREMENTS

```python
from pptx.util import Inches, Pt, Cm, Emu

# Common units
width = Inches(5)       # Inches
height = Cm(10)         # Centimeters
font_size = Pt(18)      # Points
exact_value = Emu(914400)  # English Metric Units (914400 EMU = 1 inch)

# Conversions
inches = Inches(1)
points = Pt(72)  # 72 points = 1 inch
```

-----

## 13. COMMON PATTERNS & TECHNIQUES

### Creating Title Slide

```python
title_slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]

title.text = "Main Title"
subtitle.text = "Subtitle or Author Info"
```

### Bullet Points

```python
bullet_layout = prs.slide_layouts[1]
slide = prs.slides.add_slide(bullet_layout)
shapes = slide.shapes

title_shape = shapes.title
body_shape = shapes.placeholders[1]

title_shape.text = 'Bullet Points'

tf = body_shape.text_frame
tf.text = 'First bullet point'

p = tf.add_paragraph()
p.text = 'Second bullet point'
p.level = 0

p = tf.add_paragraph()
p.text = 'Sub-bullet'
p.level = 1
```

### Two-Column Layout

```python
blank_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank_layout)

# Left column
left_box = slide.shapes.add_textbox(
    Inches(0.5), Inches(1.5), Inches(4), Inches(4)
)
left_box.text = "Left column content"

# Right column
right_box = slide.shapes.add_textbox(
    Inches(5.5), Inches(1.5), Inches(4), Inches(4)
)
right_box.text = "Right column content"
```

### Gradient Fill (workaround)

```python
# Note: python-pptx doesn't directly support gradients
# You need to use pre-formatted shapes or XML manipulation
shape.fill.solid()
shape.fill.fore_color.rgb = RGBColor(200, 200, 255)
```

### Accessing Placeholders

```python
# Placeholders are indexed differently per layout
# Common indices:
# 0 = Title
# 1 = Body/Content
# 10 = Footer

for shape in slide.placeholders:
    print(f"{shape.placeholder_format.idx}: {shape.name}")
```

### Iterating Through Slides

```python
for i, slide in enumerate(prs.slides):
    print(f"Slide {i+1}")
    for shape in slide.shapes:
        if hasattr(shape, "text"):
            print(f"  {shape.name}: {shape.text}")
```

### Error Handling

```python
try:
    prs = Presentation('existing.pptx')
except PackageNotFoundError:
    print("File not found")
    prs = Presentation()
```

-----

## 14. COMPLETE EXAMPLE

```python
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

# Create presentation
prs = Presentation()

# Title Slide
title_slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Python-pptx Demo"
subtitle.text = "Comprehensive Example"

# Content Slide with Shapes
blank_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank_layout)

# Add title
title_box = slide.shapes.add_textbox(
    Inches(0.5), Inches(0.5), Inches(9), Inches(0.5)
)
tf = title_box.text_frame
p = tf.paragraphs[0]
p.text = "Shapes and Formatting"
p.font.size = Pt(32)
p.font.bold = True

# Add rectangle with text
rect = slide.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(1), Inches(2), Inches(3), Inches(1.5)
)
rect.text = "Formatted Shape"
rect.fill.solid()
rect.fill.fore_color.rgb = RGBColor(68, 114, 196)
rect.line.color.rgb = RGBColor(0, 0, 0)
rect.line.width = Pt(2)

# Format text in shape
text_frame = rect.text_frame
for paragraph in text_frame.paragraphs:
    paragraph.alignment = PP_ALIGN.CENTER
    paragraph.font.size = Pt(20)
    paragraph.font.color.rgb = RGBColor(255, 255, 255)
    paragraph.font.bold = True

# Add image
img = slide.shapes.add_picture(
    'image.jpg',
    Inches(5), Inches(2),
    width=Inches(3)
)

# Table Slide
slide = prs.slides.add_slide(blank_layout)
table_shape = slide.shapes.add_table(
    3, 3, Inches(1), Inches(2), Inches(8), Inches(2)
)
table = table_shape.table

# Fill table
headers = ['Product', 'Sales', 'Growth']
for i, header in enumerate(headers):
    cell = table.cell(0, i)
    cell.text = header
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(68, 114, 196)

# Save
prs.save('demo.pptx')
```

-----

## Tips & Best Practices

1. **Always use `Inches()`, `Pt()`, `Cm()` for measurements** - don’t use raw numbers
1. **Access text via `text_frame`** for advanced formatting
1. **Use layout index 6 for blank slides** with maximum control
1. **Set margins** on text frames to prevent text clipping
1. **Use `RGBColor()`** for precise color control
1. **Access placeholders by index** varies by slide layout
1. **Clear text frames** with `.clear()` before adding new content
1. **Handle errors** when opening existing presentations
1. **Test layouts** - print placeholder indices to understand structure
1. **Use runs** for mixed formatting within paragraphs

-----

## Common Gotchas

- Cannot directly create gradient fills (need XML manipulation)
- Limited animation support (not available in python-pptx)
- Placeholder indices vary by slide layout
- Some properties are read-only
- Chart formatting is limited compared to PowerPoint UI
- Video/audio embedding not supported directly

-----

## Resources

- Documentation: https://python-pptx.readthedocs.io/
- GitHub: https://github.com/scanny/python-pptx
- PyPI: https://pypi.org/project/python-pptx/