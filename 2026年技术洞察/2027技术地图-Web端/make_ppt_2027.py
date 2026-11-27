# -*- coding: utf-8 -*-
"""根据 WebGIS技术地图-2027.md 的状态图例 + 参照 2026 版式，
生成 WebGIS技术地图-2027.pptx（单页）。"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

FONT = "微软雅黑"

# 2027 状态图例配色（#D3FOE4/#CFEOFC 中的 O 为笔误，按 0 处理）
STATUS = {
    "增强": RGBColor(0xD3, 0xF0, 0xE4),
    "保持": RGBColor(0xBF, 0xBF, 0xBF),
    "新增": RGBColor(0xCF, 0xE0, 0xFC),
    "预研": RGBColor(0xCC, 0xC1, 0xDA),
    "淘汰": RGBColor(0xC6, 0xD9, 0xF1),
    "暂无": RGBColor(0x9D, 0x9D, 0x9D),
}
# 文字颜色：图例指定 #1F2329，新增加粗、增强/保持常规
C_TEXT = RGBColor(0x1F, 0x23, 0x29)
C_TITLE = RGBColor(0x00, 0x00, 0x00)  # 标题沿用 2026 黑色粗体
C_CONTAIN = RGBColor(0xD9, 0xD9, 0xD9)
C_EDGE = RGBColor(0xAD, 0xAD, 0xAD)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])


def set_font(run, size=11, bold=False, color=C_TEXT, name=FONT):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn('a:ea'))
    if ea is None:
        ea = rPr.makeelement(qn('a:ea'), {})
        rPr.append(ea)
    ea.set('typeface', name)


def add_round(px, py, pw, ph, fill, adj=0.15, line=C_EDGE, line_w=0.5):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                 Inches(px), Inches(py), Inches(pw), Inches(ph))
    shp.adjustments[0] = adj
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.color.rgb = line
    shp.line.width = Pt(line_w)
    return shp


def add_node(px, py, pw, ph, text, status, fs=10.5):
    bold = (status == "新增")
    shp = add_round(px, py, pw, ph, STATUS[status], adj=0.15)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    for i, line in enumerate(text.split('\n')):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = line
        set_font(run, size=fs, bold=bold, color=C_TEXT)
    return shp


def add_title(px, py, pw, ph, text, fs):
    tb = slide.shapes.add_textbox(Inches(px), Inches(py), Inches(pw), Inches(ph))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0)
    tf.margin_right = Inches(0)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    set_font(run, size=fs, bold=True, color=C_TITLE)
    return tb


# ============ 1. 五个灰色大容器（与 2026 一致） ============
containers = [
    (0.25, 0.61, 11.27, 1.42),
    (0.23, 2.27, 4.25, 1.14),
    (5.20, 2.28, 6.40, 1.13),
    (0.25, 3.74, 11.42, 0.97),
    (0.23, 4.85, 11.44, 2.04),
]
for (px, py, pw, ph) in containers:
    add_round(px, py, pw, ph, C_CONTAIN, adj=0.06)

# ============ 2. 五个板块标题 ============
titles = [
    (0.25, 0.66, 11.27, 0.24, "1、开箱即用的WebApps", 13),
    (0.23, 2.33, 4.25, 0.24, "2、二次开发和应用定制技术", 13),
    (5.20, 2.33, 6.40, 0.24, "3、Web应用低代码构建技术(low code & nocode)", 12),
    (0.25, 3.79, 11.42, 0.24, "4、二三维 Web Components", 13),
    (0.23, 4.96, 11.44, 0.24, "5、二三维一体化Web SDK与APIs", 13),
]
for (px, py, pw, ph, t, fs) in titles:
    add_title(px, py, pw, ph, t, fs)

# ============ 3. 板块一：开箱即用的 WebApps（9 项，位置同 2026） ============
sec1 = [
    (0.51, 0.94, 0.91, 0.35, "数据上图", "保持", 10.5),
    (1.57, 0.94, 1.03, 0.35, "数据洞察", "保持", 10.5),
    (2.78, 0.94, 1.34, 0.35, "处理自动化建模", "增强", 10.5),
    (4.49, 0.94, 1.03, 0.34, "地图工作室", "保持", 10.5),
    (5.73, 0.95, 1.03, 0.35, "应用构建器", "增强", 10.5),
    (7.01, 0.96, 1.19, 0.35, "AgentX Pro", "增强", 10.5),
    (8.45, 0.94, 1.03, 0.35, "数据编辑器", "保持", 10.5),
    (9.79, 0.94, 1.32, 0.35, "全功能 WebGIS 桌面", "增强", 10.5),
    (0.51, 1.46, 10.86, 0.30, "1.1、集成与被集成技术", "保持", 11),
]
for (px, py, pw, ph, t, st, fs) in sec1:
    add_node(px, py, pw, ph, t, st, fs)

# ============ 4. 板块二：二次开发与应用定制（4 项，2026 为 3 项，新增 2.4） ============
sec2 = [
    (0.34, 2.70, 0.93, 0.50, "2.1、\n核心开发框架", "增强", 10),
    (1.33, 2.70, 0.95, 0.50, "2.2、\n通用UI组件库", "增强", 10),
    (2.34, 2.70, 1.05, 0.50, "2.3、构建&工程化\n工具&脚手架", "保持", 10),
    (3.45, 2.70, 0.93, 0.50, "2.4、WebHooks\n扩展机制", "新增", 10),
]
for (px, py, pw, ph, t, st, fs) in sec2:
    add_node(px, py, pw, ph, t, st, fs)

# ============ 5. 板块三：低代码构建（6 项，2026 为 5 项，新增 3.6） ============
sec3 = [
    (5.33, 2.66, 1.02, 0.50, "3.1、可视化应用\n构建器", "增强", 10),
    (6.40, 2.66, 0.95, 0.50, "3.2、数据源\n连接器", "保持", 10),
    (7.40, 2.66, 0.95, 0.50, "3.3、组件&模板", "增强", 10),
    (8.40, 2.66, 0.95, 0.50, "3.4、交互逻辑\n配置器", "保持", 10),
    (9.40, 2.66, 0.95, 0.50, "3.5、低代码\n组件市场", "增强", 10),
    (10.40, 2.66, 1.09, 0.50, "3.6、智能化组件、\n应用构建", "新增", 10),
]
for (px, py, pw, ph, t, st, fs) in sec3:
    add_node(px, py, pw, ph, t, st, fs)

# ============ 6. 板块四：二三维 Web Components（3 项，同 2026） ============
sec4 = [
    (0.61, 4.15, 2.70, 0.41, "4.1、纯二维 Web 组件库", "增强", 11),
    (4.05, 4.15, 3.30, 0.41, "4.2、纯三维 Web 组件库", "保持", 11),
    (7.94, 4.15, 3.30, 0.42, "4.3、二三维一体 Web 组件库", "增强", 11),
]
for (px, py, pw, ph, t, st, fs) in sec4:
    add_node(px, py, pw, ph, t, st, fs)

# ============ 7. 板块五：二三维一体化 Web SDK 与 APIs（10 项，2026 为 9 项） ============
# 顶行 3 个宽节点
sec5_top = [
    (0.40, 5.23, 2.51, 0.29, "5.1、纯二维 APIs", "保持", 10.5),
    (3.14, 5.23, 2.89, 0.29, "5.2、纯三维 APIs", "保持", 10.5),
    (6.17, 5.24, 2.62, 0.29, "5.3、二三维一体化 APIs", "保持", 10.5),
]
for (px, py, pw, ph, t, st, fs) in sec5_top:
    add_node(px, py, pw, ph, t, st, fs)

# 底行 5 个节点
sec5_bottom = [
    (0.38, 5.84, 1.46, 0.77, "5.4、数据加载技术", "增强", 10),
    (2.14, 5.86, 1.57, 0.74, "5.5、数据可视化技术", "增强", 10),
    (3.91, 5.84, 1.62, 0.77, "5.6、Web 端编辑技术", "增强", 10),
    (5.75, 5.84, 1.39, 0.77, "5.7、分析计算技术", "保持", 10),
    (7.36, 5.83, 1.46, 0.77, "5.8、多人协同技术", "增强", 10),
]
for (px, py, pw, ph, t, st, fs) in sec5_bottom:
    add_node(px, py, pw, ph, t, st, fs)

# 右侧竖排 2 个节点（5.9 原竖条拆为上下两个）
sec5_right = [
    (9.17, 5.22, 2.06, 0.66, "5.9、UGC for Web SDK", "保持", 11),
    (9.17, 5.93, 2.06, 0.66, "5.10、Web 3D\n分发引擎 v3.0", "新增", 11),
]
for (px, py, pw, ph, t, st, fs) in sec5_right:
    add_node(px, py, pw, ph, t, st, fs)

# ============ 8. 右侧图例 ============
add_title(12.44, 3.86, 0.42, 0.22, "图例", 11)
legend = [
    (12.20, 4.18, 0.90, 0.35, "增强"),
    (12.20, 4.62, 0.90, 0.34, "保持"),
    (12.20, 5.09, 0.90, 0.34, "新增"),
    (12.20, 5.53, 0.90, 0.35, "预研"),
    (12.20, 5.99, 0.90, 0.34, "淘汰"),
    (12.20, 6.44, 0.90, 0.34, "暂无"),
]
for (px, py, pw, ph, t) in legend:
    shp = add_round(px, py, pw, ph, STATUS[t], adj=0.20)
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.01)
    tf.margin_right = Inches(0.01)
    tf.margin_top = Inches(0)
    tf.margin_bottom = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = t
    set_font(run, size=10, bold=(t == "新增"), color=C_TEXT)

out = "WebGIS技术地图-2027.pptx"
prs.save(out)
print("saved:", out)
