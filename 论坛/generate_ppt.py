from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# ── Color palette ──
NAVY = RGBColor(0x1A, 0x1A, 0x2E)
DARK_BLUE = RGBColor(0x16, 0x21, 0x3E)
ACCENT = RGBColor(0xE9, 0x45, 0x60)
ACCENT_LIGHT = RGBColor(0xFF, 0x6B, 0x6B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xF0, 0xF2, 0xF5)
DARK_TEXT = RGBColor(0x2C, 0x3E, 0x50)
GRAY_TEXT = RGBColor(0x71, 0x80, 0x96)
PURPLE = RGBColor(0x66, 0x7E, 0xEA)
TEAL = RGBColor(0x31, 0x82, 0xCE)
GREEN = RGBColor(0x48, 0xBB, 0x78)
ORANGE = RGBColor(0xED, 0x89, 0x32)

def add_bg(slide, color=NAVY):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_shape(slide, left, top, width, height, color, alpha=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    if alpha is not None:
        shape.fill.fore_color.brightness = alpha
    return shape

def add_rounded_shape(slide, left, top, width, height, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def add_text_box(slide, left, top, width, height, text, font_size=18, color=DARK_TEXT, bold=False, align=PP_ALIGN.LEFT, font_name='Microsoft YaHei'):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = align
    return txBox

def add_bullet_text(slide, left, top, width, height, items, font_size=16, color=DARK_TEXT, spacing=Pt(8)):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = 'Microsoft YaHei'
        p.space_after = spacing
        p.level = 0
    return txBox

def add_accent_bar(slide, left, top, width=Inches(0.06), height=Inches(0.5), color=ACCENT):
    return add_shape(slide, left, top, width, height, color)

def add_section_header(slide, number, title):
    """Add slide number and title with accent bar"""
    add_accent_bar(slide, Inches(0.6), Inches(0.5), Inches(0.08), Inches(0.6))
    add_text_box(slide, Inches(0.85), Inches(0.45), Inches(2), Inches(0.5),
                 f'0{number}', font_size=14, color=ACCENT, bold=True)
    add_text_box(slide, Inches(0.85), Inches(0.8), Inches(10), Inches(0.7),
                 title, font_size=28, color=NAVY, bold=True)

# ════════════════════════════════════════════
# Slide 1: Title
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide, NAVY)

# Decorative elements
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), ACCENT)
add_shape(slide, Inches(0), Inches(7.42), Inches(13.333), Inches(0.08), ACCENT)

# Left accent bar
add_shape(slide, Inches(0.8), Inches(1.5), Inches(0.1), Inches(4.5), ACCENT)

# Logo circle
circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.3), Inches(1.8), Inches(1.2), Inches(1.2))
circle.fill.solid()
circle.fill.fore_color.rgb = ACCENT
circle.line.fill.background()
tf = circle.text_frame
tf.paragraphs[0].text = 'B'
tf.paragraphs[0].font.size = Pt(48)
tf.paragraphs[0].font.color.rgb = WHITE
tf.paragraphs[0].font.bold = True
tf.paragraphs[0].alignment = PP_ALIGN.CENTER
tf.vertical_anchor = MSO_ANCHOR.MIDDLE

add_text_box(slide, Inches(2.8), Inches(2.0), Inches(9), Inches(1.2),
             '简易网页论坛系统', font_size=48, color=WHITE, bold=True)
add_text_box(slide, Inches(2.8), Inches(3.3), Inches(9), Inches(0.6),
             'Simple Web Forum System — 技术分享', font_size=20, color=ACCENT_LIGHT)
add_text_box(slide, Inches(2.8), Inches(4.5), Inches(9), Inches(0.5),
             'Python Flask + JSON 文件存储 · 零数据库依赖 · 开箱即用', font_size=16, color=GRAY_TEXT)

# Bottom info
add_text_box(slide, Inches(1.3), Inches(6.2), Inches(5), Inches(0.4),
             '2026-05', font_size=14, color=GRAY_TEXT)

# ════════════════════════════════════════════
# Slide 2: Outline
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 1, '目录 CONTENTS')

items = [
    '01   项目概述',
    '02   技术栈',
    '03   系统架构',
    '04   数据模型',
    '05   路由设计',
    '06   页面展示',
    '07   核心功能亮点',
    '08   项目结构',
    '09   总结与展望',
]
add_bullet_text(slide, Inches(1.5), Inches(2.0), Inches(10), Inches(5), items, font_size=22, color=DARK_TEXT, spacing=Pt(14))

# ════════════════════════════════════════════
# Slide 3: Project Overview
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 2, '项目概述')

# Card 1
card1 = add_rounded_shape(slide, Inches(0.8), Inches(1.8), Inches(5.8), Inches(2.4), LIGHT_GRAY)
add_text_box(slide, Inches(1.1), Inches(1.95), Inches(5.3), Inches(0.4),
             '🎯  项目定位', font_size=20, color=NAVY, bold=True)
add_text_box(slide, Inches(1.1), Inches(2.5), Inches(5.3), Inches(1.5),
             '轻量级网页论坛系统，无需安装数据库即可快速搭建使用。\n'
             '目标用户为需要简单、快速部署论坛功能的个人或小团体。\n'
             '零数据库依赖，本地 JSON 文件存储，开箱即用。',
             font_size=15, color=DARK_TEXT)

# Card 2
card2 = add_rounded_shape(slide, Inches(7.0), Inches(1.8), Inches(5.5), Inches(2.4), LIGHT_GRAY)
add_text_box(slide, Inches(7.3), Inches(1.95), Inches(5.0), Inches(0.4),
             '📋  核心需求', font_size=20, color=NAVY, bold=True)
reqs = [
    '• 用户注册 / 登录 / 退出，用户名唯一',
    '• 未登录用户禁止发帖和评论',
    '• 综合闲聊、技术交流两大板块',
    '• 帖子详情页支持评论功能',
    '• 本地文件存储，无需数据库',
    '• 表单校验 + 友好的交互提示',
]
add_bullet_text(slide, Inches(7.3), Inches(2.5), Inches(5.0), Inches(1.5), reqs, font_size=14, color=DARK_TEXT, spacing=Pt(4))

# Bottom highlight
highlight = add_rounded_shape(slide, Inches(0.8), Inches(4.6), Inches(11.7), Inches(1.6), NAVY)
add_text_box(slide, Inches(1.2), Inches(4.75), Inches(11), Inches(0.4),
             '⚡ 关键指标', font_size=18, color=ACCENT_LIGHT, bold=True)
metrics = [
    '仅依赖 Flask 一个 Web 框架    |    纯 Python 实现，无外部中间件    |    3 个 JSON 文件存储全部数据    |    6 个页面覆盖全部功能',
]
add_bullet_text(slide, Inches(1.2), Inches(5.25), Inches(11), Inches(0.8), metrics, font_size=15, color=WHITE, spacing=Pt(2))

# ════════════════════════════════════════════
# Slide 4: Tech Stack
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 3, '技术栈')

stacks = [
    ('后端框架', 'Flask 3.x', 'Python 轻量级 Web 框架\n路由、模板、Session 内置', NAVY),
    ('模板引擎', 'Jinja2', 'Flask 默认模板引擎\n模板继承、变量、控制流', DARK_BLUE),
    ('前端技术', 'HTML5 + CSS3 + JS', '原生三件套\n响应式设计、CSS 变量\n表单即时校验', PURPLE),
    ('数据存储', 'JSON 文件', 'users.json / posts.json\ncomments.json\n无需数据库', GREEN),
    ('会话管理', 'Flask Session', '基于 itsdangerous 签名\n服务端 Session 管理', ORANGE),
    ('密码安全', 'Werkzeug', 'generate_password_hash\ncheck_password_hash\nscrypt 加密', ACCENT),
]

for i, (name, tech, desc, color) in enumerate(stacks):
    col = i % 3
    row = i // 3
    x = Inches(0.8 + col * 4.1)
    y = Inches(1.8 + row * 2.6)

    card = add_rounded_shape(slide, x, y, Inches(3.7), Inches(2.2), LIGHT_GRAY)
    # Top color bar
    add_shape(slide, x + Inches(0.15), y + Inches(0.15), Inches(3.4), Inches(0.06), color)
    add_text_box(slide, x + Inches(0.3), y + Inches(0.4), Inches(3.2), Inches(0.35),
                 name, font_size=15, color=GRAY_TEXT, bold=False)
    add_text_box(slide, x + Inches(0.3), y + Inches(0.75), Inches(3.2), Inches(0.4),
                 tech, font_size=20, color=color, bold=True)
    add_text_box(slide, x + Inches(0.3), y + Inches(1.25), Inches(3.2), Inches(0.8),
                 desc, font_size=13, color=DARK_TEXT)

# ════════════════════════════════════════════
# Slide 5: Architecture
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 4, '系统架构')

# Architecture layers
layers = [
    ('浏览器', '客户端 (Browser)', 'HTML / CSS / JS', PURPLE, Inches(3.5)),
    ('Flask 路由层', 'Controller', '请求分发 / Session 校验', NAVY, Inches(3.5)),
    ('模板引擎', 'View (Jinja2)', '渲染 HTML 模板', DARK_BLUE, Inches(3.5)),
    ('数据访问层', 'File I/O', 'JSON 文件读写', GREEN, Inches(3.5)),
    ('文件存储', 'Data Store', 'users.json / posts.json / comments.json', ORANGE, Inches(3.5)),
]

for i, (label, title, desc, color, width) in enumerate(layers):
    y = Inches(1.6 + i * 1.15)
    # Layer box
    box = add_rounded_shape(slide, Inches(2.5), y, Inches(8.3), Inches(0.95), LIGHT_GRAY)
    # Color indicator
    add_shape(slide, Inches(2.65), y + Inches(0.12), Inches(0.06), Inches(0.7), color)
    # Arrow between layers
    if i < len(layers) - 1:
        arrow_y = y + Inches(0.95)
        add_text_box(slide, Inches(6.0), arrow_y, Inches(1), Inches(0.3),
                     '▼', font_size=12, color=GRAY_TEXT, align=PP_ALIGN.CENTER)

    add_text_box(slide, Inches(3.0), y + Inches(0.1), Inches(2.5), Inches(0.35),
                 label, font_size=13, color=color, bold=True)
    add_text_box(slide, Inches(5.5), y + Inches(0.08), Inches(2.5), Inches(0.35),
                 title, font_size=14, color=DARK_TEXT, bold=True)
    add_text_box(slide, Inches(5.5), y + Inches(0.42), Inches(5), Inches(0.35),
                 desc, font_size=12, color=GRAY_TEXT)

# Flow annotation
add_text_box(slide, Inches(0.8), Inches(3.5), Inches(1.5), Inches(0.4),
             '请求流向 →', font_size=11, color=ACCENT, bold=True, align=PP_ALIGN.RIGHT)

# ════════════════════════════════════════════
# Slide 6: Data Model
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 5, '数据模型')

# User model
models = [
    ('👤  User (用户)', NAVY, [
        ('username', 'string (PK)', '用户名，唯一标识'),
        ('password_hash', 'string', 'scrypt 加密密码'),
        ('created_at', 'datetime', '注册时间'),
    ]),
    ('📝  Post (帖子)', ACCENT, [
        ('id', 'int (PK)', '帖子 ID，自增'),
        ('title', 'string', '帖子标题'),
        ('content', 'string', '帖子内容'),
        ('author', 'string (FK)', '发布人用户名'),
        ('board', 'enum', '板块：general / tech'),
        ('created_at', 'datetime', '发布时间'),
    ]),
    ('💬  Comment (评论)', PURPLE, [
        ('id', 'int (PK)', '评论 ID，自增'),
        ('post_id', 'int (FK)', '所属帖子 ID'),
        ('author', 'string (FK)', '评论人用户名'),
        ('content', 'string', '评论内容'),
        ('created_at', 'datetime', '评论时间'),
    ]),
]

for i, (title, color, fields) in enumerate(models):
    x = Inches(0.8 + i * 4.1)
    y = Inches(1.8)

    # Card
    card = add_rounded_shape(slide, x, y, Inches(3.7), Inches(4.5), LIGHT_GRAY)
    # Header
    header = add_rounded_shape(slide, x, y, Inches(3.7), Inches(0.65), color)
    add_text_box(slide, x + Inches(0.2), y + Inches(0.12), Inches(3.3), Inches(0.4),
                 title, font_size=16, color=WHITE, bold=True)

    # Fields
    for j, (field, ftype, desc) in enumerate(fields):
        fy = y + Inches(0.85 + j * 1.15)
        add_text_box(slide, x + Inches(0.25), fy, Inches(3.2), Inches(0.3),
                     field, font_size=14, color=DARK_TEXT, bold=True)
        add_text_box(slide, x + Inches(0.25), fy + Inches(0.3), Inches(3.2), Inches(0.25),
                     ftype, font_size=11, color=color)
        add_text_box(slide, x + Inches(0.25), fy + Inches(0.6), Inches(3.2), Inches(0.25),
                     desc, font_size=11, color=GRAY_TEXT)

# Relationship note
note = add_rounded_shape(slide, Inches(0.8), Inches(6.5), Inches(11.7), Inches(0.6), LIGHT_GRAY)
add_text_box(slide, Inches(1.1), Inches(6.55), Inches(11.2), Inches(0.5),
             '🔗 关系：User (1) ──→ 发布 ──→ Post (N)      User (1) ──→ 发表 ──→ Comment (N)      Post (1) ──→ 包含 ──→ Comment (N)',
             font_size=14, color=DARK_TEXT)

# ════════════════════════════════════════════
# Slide 7: Routes
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 6, '路由设计')

headers = ['路由', '方法', '用途', '需要登录']
rows = [
    ['/                    ', 'GET', '首页：板块标签 + 帖子列表', '否'],
    ['/register            ', 'GET/POST', '用户注册', '否'],
    ['/login               ', 'GET/POST', '用户登录', '否'],
    ['/logout              ', 'GET', '退出登录', '否'],
    ['/create              ', 'GET/POST', '发布新帖', '是'],
    ['/post/<id>           ', 'GET', '帖子详情 + 评论列表', '否'],
    ['/post/<id>/comment   ', 'POST', '提交评论', '是'],
]

# Table header
x0, y0 = Inches(0.8), Inches(1.8)
col_x = [Inches(0.8), Inches(4.0), Inches(5.5), Inches(11.0)]
col_w = [Inches(3.2), Inches(1.5), Inches(5.5), Inches(1.5)]

for ci, hdr in enumerate(headers):
    hdr_shape = add_shape(slide, col_x[ci], y0, col_w[ci], Inches(0.5), NAVY)
    add_text_box(slide, col_x[ci] + Inches(0.1), y0 + Inches(0.08), col_w[ci] - Inches(0.2), Inches(0.35),
                 hdr, font_size=13, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

for ri, row in enumerate(rows):
    row_y = y0 + Inches(0.5 + ri * 0.55)
    bg_color = LIGHT_GRAY if ri % 2 == 0 else WHITE
    for ci, cell in enumerate(row):
        cell_shape = add_shape(slide, col_x[ci], row_y, col_w[ci], Inches(0.55), bg_color)
        if ri < len(rows) - 1:
            # bottom border
            add_shape(slide, col_x[ci], row_y + Inches(0.54), col_w[ci], Inches(0.01), RGBColor(0xE2, 0xE8, 0xF0))
        txt_color = ACCENT if cell == '是' else DARK_TEXT
        add_text_box(slide, col_x[ci] + Inches(0.1), row_y + Inches(0.1), col_w[ci] - Inches(0.2), Inches(0.35),
                     cell, font_size=13, color=txt_color, align=PP_ALIGN.CENTER)

# ════════════════════════════════════════════
# Slide 8: Pages
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 7, '页面展示')

pages = [
    ('🏠  首页', '板块切换标签、帖子卡片列表\n登录/发帖入口、空状态提示', NAVY),
    ('📄  帖子详情', '完整内容展示、评论列表\n评论输入框（登录用户）', ACCENT),
    ('👤  注册 / 登录', '居中卡片表单、前端 JS 校验\n后端二次校验、错误提示', PURPLE),
    ('✏️  发帖页面', '板块选择下拉、标题输入\n正文编辑器、发布按钮', GREEN),
]

for i, (title, desc, color) in enumerate(pages):
    col = i % 2
    row = i // 2
    x = Inches(0.8 + col * 6.2)
    y = Inches(1.8 + row * 2.6)

    card = add_rounded_shape(slide, x, y, Inches(5.8), Inches(2.2), LIGHT_GRAY)
    # Left accent
    add_shape(slide, x + Inches(0.15), y + Inches(0.3), Inches(0.06), Inches(1.6), color)
    add_text_box(slide, x + Inches(0.5), y + Inches(0.35), Inches(5.0), Inches(0.4),
                 title, font_size=20, color=color, bold=True)
    add_text_box(slide, x + Inches(0.5), y + Inches(0.9), Inches(5.0), Inches(1.0),
                 desc, font_size=15, color=DARK_TEXT)

# Bottom tip
add_text_box(slide, Inches(0.8), Inches(6.7), Inches(11.7), Inches(0.4),
             '💡 所有页面均采用响应式设计，桌面端最大宽度 900px 居中，移动端自适应铺满',
             font_size=13, color=GRAY_TEXT)

# ════════════════════════════════════════════
# Slide 9: Key Features
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 8, '核心功能亮点')

features = [
    ('🔐', '用户认证体系', '用户名唯一性校验\n密码 scrypt 哈希加密\nSession 会话管理\n登录态访问控制', NAVY),
    ('📋', '双重表单校验', '前端 JS 即时校验\n后端 Python 二次校验\n空内容 / 格式错误提示\n统一错误展示风格', ACCENT),
    ('📦', '零依赖数据存储', 'JSON 文件持久化\n自动创建数据目录\n无需安装数据库\n数据可读可迁移', GREEN),
    ('🎨', '精致 UI 设计', '深蓝 + 暖橙配色方案\n卡片式布局 + 圆角阴影\n响应式移动端适配\n微交互动画效果', PURPLE),
    ('🛡️', '安全防护', '密码不存明文\nSession 签名防篡改\n未登录用户访问控制\n输入长度限制', ORANGE),
    ('🚀', '开箱即用', 'pip install 即完成配置\nPython 单文件主程序\n结构化模板分离\n浏览器直接访问', TEAL),
]

for i, (icon, title, desc, color) in enumerate(features):
    col = i % 3
    row = i // 3
    x = Inches(0.8 + col * 4.1)
    y = Inches(1.8 + row * 2.7)

    card = add_rounded_shape(slide, x, y, Inches(3.7), Inches(2.3), LIGHT_GRAY)
    add_shape(slide, x + Inches(0.15), y + Inches(0.15), Inches(3.4), Inches(0.06), color)
    add_text_box(slide, x + Inches(0.3), y + Inches(0.4), Inches(3.2), Inches(0.5),
                 f'{icon}  {title}', font_size=17, color=color, bold=True)
    add_text_box(slide, x + Inches(0.3), y + Inches(1.0), Inches(3.2), Inches(1.2),
                 desc, font_size=13, color=DARK_TEXT)

# ════════════════════════════════════════════
# Slide 10: Project Structure
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, WHITE)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.06), NAVY)

add_section_header(slide, 9, '项目结构')

# Tree visualization
tree_lines = [
    ('📁  论坛/', '', NAVY, True),
    ('├── 📄  app.py', 'Flask 主应用（路由、数据读写、认证逻辑）', NAVY, False),
    ('├── 📄  requirements.txt', 'Python 依赖（flask >= 3.0）', NAVY, False),
    ('├── 📁  data/', '', DARK_BLUE, True),
    ('│   ├── 📄  users.json', '用户数据', DARK_BLUE, False),
    ('│   ├── 📄  posts.json', '帖子数据', DARK_BLUE, False),
    ('│   └── 📄  comments.json', '评论数据', DARK_BLUE, False),
    ('└── 📁  templates/', '', PURPLE, True),
    ('    ├── 📄  base.html', '基础布局模板（导航栏、Flash消息、通用样式）', PURPLE, False),
    ('    ├── 📄  index.html', '首页（板块切换 + 帖子列表）', PURPLE, False),
    ('    ├── 📄  login.html', '登录页', PURPLE, False),
    ('    ├── 📄  register.html', '注册页', PURPLE, False),
    ('    ├── 📄  create_post.html', '发帖页', PURPLE, False),
    ('    └── 📄  post_detail.html', '帖子详情页（含评论系统）', PURPLE, False),
]

y = Inches(1.8)
for line, desc, color, is_dir in tree_lines:
    add_text_box(slide, Inches(1.0), y, Inches(4.5), Inches(0.33),
                 line, font_size=14 if not is_dir else 15, color=color, bold=is_dir)
    if desc:
        add_text_box(slide, Inches(5.8), y, Inches(6.5), Inches(0.33),
                     desc, font_size=13, color=GRAY_TEXT)
    y += Inches(0.35)

# Stats card
stats = add_rounded_shape(slide, Inches(0.8), Inches(6.5), Inches(11.7), Inches(0.6), NAVY)
add_text_box(slide, Inches(1.1), Inches(6.55), Inches(11.2), Inches(0.5),
             '📊  总计：1 个 Python 主程序 + 6 个 HTML 模板 + 3 个 JSON 数据文件 + 1 个依赖配置文件',
             font_size=14, color=WHITE)

# ════════════════════════════════════════════
# Slide 11: Summary
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), ACCENT)
add_shape(slide, Inches(0), Inches(7.42), Inches(13.333), Inches(0.08), ACCENT)

add_text_box(slide, Inches(1.5), Inches(1.5), Inches(10), Inches(0.8),
             '总结与展望', font_size=40, color=WHITE, bold=True)

add_shape(slide, Inches(1.5), Inches(2.5), Inches(3), Inches(0.06), ACCENT)

# Achievements
add_text_box(slide, Inches(1.5), Inches(3.0), Inches(10), Inches(0.5),
             '✅  已实现', font_size=22, color=GREEN, bold=True)

achievements = [
    '• 完整的用户认证系统（注册、登录、退出、Session 管理）',
    '• 双板块帖子发布与浏览（综合闲聊、技术交流）',
    '• 嵌套评论系统，支持按时间排序展示',
    '• 前端 + 后端双重表单校验与友好的错误提示',
    '• 纯本地 JSON 文件存储，无需任何外部数据库',
    '• 精致 UI，深蓝暖橙配色，卡片布局，响应式适配',
]
add_bullet_text(slide, Inches(1.5), Inches(3.6), Inches(10), Inches(2.5), achievements, font_size=16, color=WHITE, spacing=Pt(10))

# Future
add_text_box(slide, Inches(1.5), Inches(5.8), Inches(10), Inches(0.5),
             '🔮  可扩展方向', font_size=22, color=ACCENT_LIGHT, bold=True)

future = [
    '• 支持 Markdown 富文本编辑 · 用户个人主页 · 帖子搜索与分页 · 管理员后台',
]
add_bullet_text(slide, Inches(1.5), Inches(6.3), Inches(10), Inches(0.6), future, font_size=15, color=GRAY_TEXT, spacing=Pt(4))

# ════════════════════════════════════════════
# Slide 12: Thank You
# ════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, NAVY)
add_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), ACCENT)
add_shape(slide, Inches(0), Inches(7.42), Inches(13.333), Inches(0.08), ACCENT)

add_text_box(slide, Inches(1.5), Inches(2.5), Inches(10), Inches(1.0),
             '谢谢', font_size=64, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
add_text_box(slide, Inches(1.5), Inches(3.8), Inches(10), Inches(0.6),
             'THANK YOU', font_size=28, color=ACCENT, align=PP_ALIGN.CENTER)

add_shape(slide, Inches(5.5), Inches(4.8), Inches(2.3), Inches(0.06), ACCENT)

add_text_box(slide, Inches(1.5), Inches(5.2), Inches(10), Inches(0.5),
             'Q & A', font_size=24, color=GRAY_TEXT, align=PP_ALIGN.CENTER)

# Save
output_path = '简易网页论坛系统_技术文稿.pptx'
prs.save(output_path)
print(f'PPT generated: {output_path}')