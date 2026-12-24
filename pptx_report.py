"""
pptx_report.py
--------------
Auto-generates a customer-ready, 5-slide management PowerPoint straight from
the same summary dict build_report() already returns — no separate data
entry needed.

DESIGN (v2): same Alphacore case-study palette as before (terracotta accent,
charcoal headlines, mint tiles) but a more polished, message-led layout:
  1. Executive summary  — one-sentence headline, KPI cards, trap-health bar,
                          auto-written "Key takeaways" box, optional photo.
  2. Cost impact        — "what early detection protects" message + chart.
  3. Return on investment — big payback number + cumulative savings chart.
  4. Traps needing attention — table with status chips and a recommended
                          action per trap.
  5. Next steps         — auto-written action list + thank-you / logo.

Needs the two logo PNGs in ./assets/ next to this file
(alphacore_icon.png, alphacore_logo_full.png). Public function signature is
unchanged: build_pptx_report(summary, month_label, out_path,
investment_confirmed=True, install_photo_path=None).
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets')
ICON_PATH = os.path.join(ASSETS_DIR, 'alphacore_icon.png')
FULL_LOGO_PATH = os.path.join(ASSETS_DIR, 'alphacore_logo_full.png')

TERRACOTTA = RGBColor(0xB8, 0x71, 0x4A)
TERRACOTTA_LIGHT = RGBColor(0xF6, 0xE9, 0xE0)
CHARCOAL = RGBColor(0x2C, 0x38, 0x30)
SAGE_GREY = RGBColor(0x54, 0x6B, 0x5E)
SAGE_GREEN = RGBColor(0x5E, 0x9C, 0x76)
SAGE_LIGHT = RGBColor(0xE3, 0xF1, 0xE8)
CAPTION_GREY = RGBColor(0x7A, 0x8A, 0x80)
TILE_BG = RGBColor(0xF4, 0xFA, 0xF6)
TILE_BORDER = RGBColor(0xD2, 0xE8, 0xD8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ALERT_RED = RGBColor(0xB0, 0x2A, 0x2A)
ALERT_RED_LIGHT = RGBColor(0xF8, 0xE3, 0xE3)
AMBER = RGBColor(0xD9, 0x9A, 0x2B)
AMBER_LIGHT = RGBColor(0xFB, 0xF0, 0xD9)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
MARGIN = Inches(0.55)
CONTENT_W = SLIDE_W - 2 * MARGIN
FONT = 'Arial'


# ---------------------------------------------------------------- helpers
def _fmt_rs(v):
    if v is None:
        return "—"
    if abs(v) >= 10000000:
        return f"₹{v/10000000:.2f} Cr"
    if abs(v) >= 100000:
        return f"₹{v/100000:.2f} L"
    return f"₹{v:,.0f}"


def _pretty(name):
    return (name or '').replace('_', ' ')


def _short(text, n=46):
    text = text or ''
    return text if len(text) <= n else text[:n - 1].rstrip() + '…'


def _blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _textbox(slide, left, top, width, height, text, size=14, bold=False, italic=False,
             color=CHARCOAL, align=PP_ALIGN.LEFT, anchor=None, caps=False, spacing=None):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    if anchor is not None:
        tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if spacing:
        p.line_spacing = spacing
    run = p.add_run()
    run.text = text.upper() if caps else text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = FONT
    return box


def _rect(slide, left, top, width, height, fill, line=None, shape=MSO_SHAPE.RECTANGLE, line_w=1.0):
    s = slide.shapes.add_shape(shape, left, top, width, height)
    s.shadow.inherit = False
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(line_w)
    return s


def _header(slide, eyebrow_text):
    """Logo + wordmark top-left, eyebrow label top-right-aligned under a thin
    terracotta rule — gives every slide the same recognisable frame."""
    if os.path.exists(ICON_PATH):
        slide.shapes.add_picture(ICON_PATH, MARGIN, Inches(0.32), height=Inches(0.42))
        wm_left = MARGIN + Inches(0.55)
    else:
        wm_left = MARGIN
    _textbox(slide, wm_left, Inches(0.3), Inches(4), Inches(0.3),
             'ALPHACORE', size=15, bold=True, color=CHARCOAL)
    _textbox(slide, wm_left, Inches(0.6), Inches(4.5), Inches(0.25),
             'Industrial IoT  ·  Plant Intelligence', size=9.5, color=CAPTION_GREY)
    _textbox(slide, SLIDE_W - MARGIN - Inches(5), Inches(0.42), Inches(5), Inches(0.3),
             eyebrow_text, size=11, bold=True, color=TERRACOTTA, align=PP_ALIGN.RIGHT, caps=True)
    ln = slide.shapes.add_connector(1, MARGIN, Inches(0.98), MARGIN + CONTENT_W, Inches(0.98))
    ln.line.color.rgb = TILE_BORDER
    ln.line.width = Pt(1.25)


def _footer(slide, client_name, page_no, total_pages):
    _textbox(slide, MARGIN, Inches(7.08), Inches(9), Inches(0.25),
             f'Alphacore SteamGuard™  ·  {_pretty(client_name)} — Monthly Report', size=9, color=CAPTION_GREY)
    _textbox(slide, SLIDE_W - MARGIN - Inches(1), Inches(7.08), Inches(1), Inches(0.25),
             f'{page_no} / {total_pages}', size=9, color=CAPTION_GREY, align=PP_ALIGN.RIGHT)


def _title(slide, text, top=Inches(1.2), width=None, size=26):
    return _textbox(slide, MARGIN, top, width or CONTENT_W, Inches(0.9), text,
                    size=size, bold=True, color=CHARCOAL, spacing=0.95)


def _kpi_card(slide, left, top, width, height, big, small, accent=TERRACOTTA, big_size=30, dark=False):
    """Card with a coloured accent strip on the left — number, then label."""
    card = _rect(slide, left, top, width, height, CHARCOAL if dark else WHITE,
                 line=None if dark else TILE_BORDER, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    card.adjustments[0] = 0.08
    if not dark:
        _rect(slide, left, top + Inches(0.18), Inches(0.07), height - Inches(0.36), accent)
    tx_left = left + Inches(0.28)
    tx_w = width - Inches(0.4)
    _textbox(slide, tx_left, top + height * 0.16, tx_w, height * 0.5, big,
             size=big_size, bold=True, color=WHITE if dark else accent, anchor=MSO_ANCHOR.MIDDLE)
    _textbox(slide, tx_left, top + height * 0.64, tx_w, height * 0.3, small,
             size=10.5, bold=True, color=WHITE if dark else SAGE_GREY)


def _section_label(slide, left, top, text, width=Inches(6)):
    _textbox(slide, left, top, width, Inches(0.3), text, size=11, bold=True, color=TERRACOTTA, caps=True)


def _bullets_box(slide, left, top, width, height, title, bullets, fill=TERRACOTTA_LIGHT, accent=TERRACOTTA,
                 size=11.5):
    _rect(slide, left, top, width, height, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.05
    _rect(slide, left, top + Inches(0.15), Inches(0.07), height - Inches(0.3), accent)
    _textbox(slide, left + Inches(0.3), top + Inches(0.14), width - Inches(0.5), Inches(0.3),
             title, size=11, bold=True, color=accent, caps=True)
    box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.5), width - Inches(0.5), height - Inches(0.6))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, b in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(5)
        r0 = p.add_run()
        r0.text = '▪  '
        r0.font.size = Pt(size)
        r0.font.color.rgb = accent
        r0.font.name = FONT
        r1 = p.add_run()
        r1.text = b
        r1.font.size = Pt(size)
        r1.font.color.rgb = CHARCOAL
        r1.font.name = FONT


# ---------------------------------------------------------------- charts
def _style_axes(chart, val_fmt='#,##0', val_size=10):
    chart.category_axis.tick_labels.font.size = Pt(11)
    chart.category_axis.tick_labels.font.color.rgb = CHARCOAL
    chart.category_axis.format.line.color.rgb = TILE_BORDER
    chart.value_axis.tick_labels.font.size = Pt(val_size)
    chart.value_axis.tick_labels.font.color.rgb = CAPTION_GREY
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE8, 0xEE, 0xEA)
    chart.value_axis.format.line.fill.background()
    chart.value_axis.tick_labels.number_format = val_fmt
    chart.value_axis.tick_labels.number_format_is_linked = False


def _add_cost_impact_chart(slide, left, top, width, height, loss_scenarios):
    days = [7, 15, 30, 90]
    cd = CategoryChartData()
    cd.categories = [f'{d} days' for d in days]
    cd.add_series('Potential loss (₹ Lakh)', tuple(loss_scenarios[d]['potential_loss_rs'] / 100000 for d in days))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, left, top, width, height, cd)
    ch = gf.chart
    ch.has_title = False
    ch.has_legend = False
    plot = ch.plots[0]
    plot.gap_width = 55
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.show_value = True
    dl.number_format = '"₹"0.00" L"'
    dl.number_format_is_linked = False
    dl.font.size = Pt(11)
    dl.font.bold = True
    dl.font.color.rgb = CHARCOAL
    colors = [RGBColor(0xD2, 0xE8, 0xD8), RGBColor(0x9C, 0xC2, 0xA8), RGBColor(0xE0, 0xA9, 0x86), TERRACOTTA]
    for pt, c in zip(plot.series[0].points, colors):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = c
    _style_axes(ch, val_fmt='0.0')
    return gf


def _add_cumulative_savings_chart(slide, left, top, width, height, monthly_saving, investment):
    months = [f'M{i}' for i in range(1, 13)]
    cd = CategoryChartData()
    cd.categories = months
    cd.add_series('Cumulative savings (₹ Lakh)', tuple(monthly_saving * i / 100000 for i in range(1, 13)))
    cd.add_series('Investment (₹ Lakh)', tuple(investment / 100000 for _ in range(12)))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, left, top, width, height, cd)
    ch = gf.chart
    ch.has_title = False
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(10.5)
    ch.legend.font.color.rgb = CHARCOAL
    s0, s1 = ch.plots[0].series
    s0.format.line.color.rgb = TERRACOTTA
    s0.format.line.width = Pt(2.75)
    s0.smooth = False
    s0.marker.style = 8
    s0.marker.size = 7
    s0.marker.format.fill.solid()
    s0.marker.format.fill.fore_color.rgb = TERRACOTTA
    s0.marker.format.line.color.rgb = WHITE
    s1.format.line.color.rgb = SAGE_GREY
    s1.format.line.width = Pt(1.75)
    s1.format.line.dash_style = 2
    s1.smooth = False
    s1.marker.style = -4142
    _style_axes(ch, val_fmt='0.0')
    return gf


# ---------------------------------------------------------------- table
def _recommended_action(row):
    status = row['status']
    hrs = row['leak_hours']
    if status == 'Leak + Block':
        return 'Inspect & replace trap'
    if status == 'Block':
        return 'Clear blockage / check strainer'
    if hrs >= 100:
        return 'Priority: repair this week'
    if hrs >= 40:
        return 'Schedule repair within 2 weeks'
    return 'Plan at next shutdown'


def _add_trap_table(slide, left, top, width, trap_rows):
    HEADER_H = Inches(0.45)
    ROW_H = Inches(0.52)
    n_rows = len(trap_rows) + 1
    cols = [0.31, 0.09, 0.08, 0.09, 0.10, 0.13, 0.20]
    gf = slide.shapes.add_table(n_rows, len(cols), left, top, width, HEADER_H + ROW_H * len(trap_rows))
    # plain table — remove the default banded style so our own fills show cleanly
    tbl = gf.table
    tblPr = gf._element.graphic.graphicData.tbl.tblPr
    tblPr.set('bandRow', '0')
    tblPr.set('firstRow', '0')
    tbl.rows[0].height = HEADER_H
    for r in range(1, n_rows):
        tbl.rows[r].height = ROW_H
    for i, frac in enumerate(cols):
        tbl.columns[i].width = Emu(int(width * frac))

    headers = ['Trap ID', 'Status', 'Events', 'Leak hrs', 'Steam lost (T)', 'Est. cost / month', 'Recommended action']
    for c, h in enumerate(headers):
        cell = tbl.cell(0, c)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = CHARCOAL
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.08)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c in (0, 6) else PP_ALIGN.CENTER
        run = p.runs[0]
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = WHITE
        run.font.name = FONT

    chip = {'Leak': (TERRACOTTA, TERRACOTTA_LIGHT), 'Block': (SAGE_GREY, SAGE_LIGHT),
            'Leak + Block': (ALERT_RED, ALERT_RED_LIGHT), 'Other': (CAPTION_GREY, TILE_BG)}
    for r, row in enumerate(trap_rows, start=1):
        status = row['status']
        events = row['leak_events'] + row['block_events']
        values = [row['trap_id'], status, str(events), f"{row['leak_hours']:.1f}",
                  f"{row['steam_lost_tons']:.2f}", _fmt_rs(row['monthly_cost_rs']), _recommended_action(row)]
        for c, val in enumerate(values):
            cell = tbl.cell(r, c)
            cell.text = val
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if r % 2 else TILE_BG
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c in (0, 6) else PP_ALIGN.CENTER
            run = p.runs[0]
            run.font.name = FONT
            run.font.size = Pt(10)
            run.font.color.rgb = CHARCOAL
            if c == 0:
                run.font.bold = True
            if c == 1:
                fg, bg = chip.get(status, chip['Other'])
                cell.fill.fore_color.rgb = bg
                run.font.color.rgb = fg
                run.font.bold = True
            if c == 5:
                run.font.bold = True
            if c == 6:
                run.font.color.rgb = SAGE_GREY
    return gf


# ---------------------------------------------------------------- photo
def _enhance_plant_photo(src_path, out_path):
    """Plant photos are often red-tinted from paint/lighting. A gray-world
    white balance makes that worse, so instead: leave hue alone, cut
    saturation ~45%, raise brightness, light contrast + sharpen."""
    from PIL import Image, ImageEnhance
    import numpy as np

    im = Image.open(src_path).convert('RGB')
    h, s, v = im.convert('HSV').split()
    s_arr = np.clip(np.asarray(s).astype(np.float32) * 0.55, 0, 255).astype(np.uint8)
    v_arr = np.clip(np.asarray(v).astype(np.float32) * 1.18 + 12, 0, 255).astype(np.uint8)
    out = Image.merge('HSV', (h, Image.fromarray(s_arr), Image.fromarray(v_arr))).convert('RGB')
    out = ImageEnhance.Contrast(out).enhance(1.08)
    out = ImageEnhance.Sharpness(out).enhance(1.1)
    out.save(out_path, quality=92)
    return out_path


# ---------------------------------------------------------------- content
def _headline(summary, month_label):
    flagged, monitored = summary['traps_flagged'], summary['traps_monitored']
    steam = summary['steam_lost_tons']
    cost = steam * summary['cost_per_ton']
    if summary['leak_hours'] > 0 and steam > 0:
        return (f'{flagged} of {monitored} traps needed attention in {month_label.split()[0]}. '
                f'{steam:.1f} T of steam worth {_fmt_rs(cost)} was lost to leaks — '
                f'each one was detected by SteamGuard.')
    if summary['block_events'] > 0:
        return (f'{flagged} of {monitored} traps raised alerts in {month_label.split()[0]}, '
                f'all blockages — no steam-loss cost this month.')
    return f'All {monitored} traps ran clean in {month_label.split()[0]} — no leaks or blockages detected.'


def _takeaways(summary):
    pts = []
    traps = [t for t in (summary.get('trap_breakdown') or []) if t['leak_hours'] > 0]
    total_h = summary['leak_hours']
    if traps and total_h > 0:
        top = traps[0]
        pts.append(f'Biggest contributor: {_short(top["trap_id"], 40)} — {top["leak_hours"]:.0f} leak hours '
                   f'({top["leak_hours"] / total_h:.0%} of the month\'s total).')
        if len(traps) >= 3:
            top3 = sum(t['leak_hours'] for t in traps[:3])
            pts.append(f'Just 3 traps account for {top3 / total_h:.0%} of all leak hours — '
                       f'fixing them recovers most of the loss.')
    elif summary['block_events'] > 0:
        pts.append(f'{summary["block_events"]} blockage events logged — they carry no steam-loss cost '
                   f'but need clearing to restore trap function.')
    monitored = summary['traps_monitored']
    if monitored:
        pts.append(f'{summary["healthy_traps"]} of {monitored} traps '
                   f'({summary["healthy_traps"] / monitored:.0%}) ran clean all month.')
    if summary.get('avoidable_loss_30day'):
        pts.append(f'Real-time alerts protect up to {_fmt_rs(summary["avoidable_loss_30day"])} a month '
                   f'versus a 30-day manual inspection cycle.')
    return pts[:3] or ['No significant events this month.']


def _next_steps(summary, top_traps):
    steps = []
    if top_traps:
        names = ', '.join(_short(t['trap_id'].split('/')[0] if '/' in t['trap_id'] else t['trap_id'], 20)
                          for t in top_traps[:3])
        steps.append(('Repair the highest-loss traps',
                      f'Prioritise {names} — they drive most of this month\'s steam loss.'))
    else:
        steps.append(('Keep the current cycle',
                      'No trap crossed the leak-hours threshold — continue routine monitoring.'))
    steps.append(('Track the improvement next month',
                  'SteamGuard will keep monitoring — repaired traps should drop off next month\'s report.'))
    return steps


# ---------------------------------------------------------------- build
def build_pptx_report(summary, month_label, out_path, investment_confirmed=True, install_photo_path=None):
    """
    summary: dict returned by report_engine.build_report() (second value).
    month_label: e.g. "July 2026".
    investment_confirmed: False -> a caption on the ROI slide flags the
        investment as a placeholder.
    install_photo_path: optional plant photo; auto colour-corrected and
        placed top-right of slide 1.
    """
    client_name = summary['client_name']
    cname = _pretty(client_name)
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    total_pages = 5
    gap = Inches(0.22)
    card_w = int((CONTENT_W - 3 * gap) / 4)

    LEAK_HOURS_THRESHOLD = 10
    trap_rows = summary.get('trap_breakdown') or []
    top_traps = [t for t in trap_rows if t['leak_hours'] > LEAK_HOURS_THRESHOLD][:8]

    # ============ Slide 1: Executive summary ============
    s1 = _blank_slide(prs)
    _header(s1, 'Monthly monitoring report')
    text_w = Inches(8.2)
    _textbox(s1, MARGIN, Inches(1.2), text_w, Inches(0.6), f'{cname} — {month_label}',
             size=30, bold=True, color=CHARCOAL)
    _textbox(s1, MARGIN, Inches(1.8), text_w, Inches(0.35),
             'SteamGuard™ steam trap monitoring · executive summary', size=13, italic=True, color=SAGE_GREY)
    _rect(s1, MARGIN, Inches(2.28), Inches(0.9), Emu(38100), TERRACOTTA)
    _textbox(s1, MARGIN, Inches(2.45), text_w, Inches(1.0), _headline(summary, month_label),
             size=14.5, color=CHARCOAL, spacing=1.05)

    if install_photo_path:
        from PIL import Image
        enhanced = os.path.join(os.path.dirname(out_path), '_install_photo_enhanced.jpg')
        try:
            _enhance_plant_photo(install_photo_path, enhanced)
            photo = enhanced
        except Exception:
            photo = install_photo_path
        bl, bt, bw, bh = Inches(9.1), Inches(1.2), SLIDE_W - MARGIN - Inches(9.1), Inches(2.2)
        _rect(s1, bl, bt, bw, bh, WHITE, line=TILE_BORDER, shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.04
        pad = Inches(0.1)
        with Image.open(photo) as im:
            iw, ih = im.size
        aw, ah = bw - 2 * pad, bh - 2 * pad
        if iw / ih > aw / ah:
            pw, ph = aw, int(aw / (iw / ih))
        else:
            ph, pw = ah, int(ah * (iw / ih))
        s1.shapes.add_picture(photo, bl + pad + (aw - pw) // 2, bt + pad + (ah - ph) // 2, width=pw, height=ph)

    cards = [
        (str(summary['traps_monitored']), 'steam traps monitored', SAGE_GREEN),
        (str(summary['traps_flagged']), 'traps flagged this month', TERRACOTTA),
        (f'{summary["leak_hours"]:,.0f}', 'leak hours logged', AMBER),
        (f'{summary["steam_lost_tons"]:.2f} T', 'steam lost this month', ALERT_RED),
    ]
    x = MARGIN
    for big, small, accent in cards:
        _kpi_card(s1, x, Inches(3.65), card_w, Inches(1.35), big, small, accent=accent)
        x += card_w + gap

    # trap-health bar
    left_w = Inches(5.6)
    _section_label(s1, MARGIN, Inches(5.3), 'Trap health this month')
    monitored = max(summary['traps_monitored'], 1)
    healthy = max(0, summary['healthy_traps'])
    flagged_n = max(0, monitored - healthy)
    bar_top, bar_h = Inches(5.7), Inches(0.42)
    healthy_w = int(left_w * healthy / monitored)
    if healthy > 0:
        r = _rect(s1, MARGIN, bar_top, max(healthy_w, Inches(0.5)), bar_h, SAGE_GREEN)
        tf = r.text_frame
        tf.text = f'{healthy} healthy'
        tf.paragraphs[0].runs[0].font.size = Pt(11)
        tf.paragraphs[0].runs[0].font.bold = True
        tf.paragraphs[0].runs[0].font.color.rgb = WHITE
        tf.paragraphs[0].runs[0].font.name = FONT
    if flagged_n > 0:
        r = _rect(s1, MARGIN + healthy_w, bar_top, max(left_w - healthy_w, Inches(0.5)), bar_h, TERRACOTTA)
        tf = r.text_frame
        tf.text = f'{flagged_n} flagged'
        tf.paragraphs[0].runs[0].font.size = Pt(11)
        tf.paragraphs[0].runs[0].font.bold = True
        tf.paragraphs[0].runs[0].font.color.rgb = WHITE
        tf.paragraphs[0].runs[0].font.name = FONT
    _textbox(s1, MARGIN, Inches(6.25), left_w, Inches(0.5),
             f'Leak events: {summary["leak_events"]:,}   ·   Block events: {summary["block_events"]:,}   ·   '
             f'Total alerts: {summary["leak_events"] + summary["block_events"]:,}',
             size=11, color=SAGE_GREY)

    tk_left = MARGIN + left_w + Inches(0.35)
    _bullets_box(s1, tk_left, Inches(5.25), SLIDE_W - MARGIN - tk_left, Inches(1.7),
                 'Key takeaways', _takeaways(summary), size=10.5)
    _footer(s1, client_name, 1, total_pages)

    # ============ Slide 2: Cost impact ============
    s2 = _blank_slide(prs)
    _header(s2, 'Detection & cost impact')
    steam_cost = summary['steam_lost_tons'] * summary['cost_per_ton']
    if summary['leak_hours'] == 0:
        t2 = 'No steam-loss cost this month'
        sub2 = 'Only blockages (if any) were detected — these carry no steam-loss cost under this model.'
    else:
        t2 = (f'Early detection protects up to {_fmt_rs(summary["avoidable_loss_30day"])} a month')
        sub2 = (f'This month\'s leaks cost {_fmt_rs(steam_cost)} at ₹{summary["cost_per_ton"]:,.0f}/tonne. '
                f'Left unnoticed until a monthly manual round, the same leaks would cost far more.')
    _title(s2, t2)
    _textbox(s2, MARGIN, Inches(1.85), CONTENT_W, Inches(0.6), sub2, size=13, color=SAGE_GREY, spacing=1.05)

    tiles2 = [
        (f'{summary["steam_lost_tons"]:.2f} T', 'steam lost this month', ALERT_RED),
        (_fmt_rs(steam_cost), 'cost this month', TERRACOTTA),
        (_fmt_rs(summary['annual_steam_value_rs']), 'annualised value at risk', AMBER),
        (_fmt_rs(summary['avoidable_loss_30day']), 'avoidable loss (30-day cycle)', SAGE_GREEN),
    ]
    x = MARGIN
    for big, small, accent in tiles2:
        _kpi_card(s2, x, Inches(2.65), card_w, Inches(1.3), big, small, accent=accent, big_size=26)
        x += card_w + gap

    chart_w = Inches(8.1)
    _section_label(s2, MARGIN, Inches(4.2), 'What leaks would cost if left undetected')
    _add_cost_impact_chart(s2, MARGIN, Inches(4.5), chart_w, Inches(2.45), summary['loss_scenarios'])
    side_left = MARGIN + chart_w + Inches(0.3)
    _bullets_box(s2, side_left, Inches(4.35), SLIDE_W - MARGIN - side_left, Inches(2.55), 'How to read this', [
        'Each bar assumes every leaking trap runs unnoticed until the next manual inspection round.',
        'SteamGuard alerts within ~15 minutes, so the real loss is a fraction of these figures.',
        'The 30-day bar is the avoidable loss used for the payback calculation.',
    ], size=10.5)
    _footer(s2, client_name, 2, total_pages)

    # ============ Slide 3: ROI ============
    s3 = _blank_slide(prs)
    _header(s3, 'Return on investment')
    pb = summary.get('payback_months')
    if pb:
        t3 = f'SteamGuard pays for itself in about {pb:.1f} months'
    elif summary.get('roi_x'):
        t3 = f'ROI of {summary["roi_x"]:.1f}x this month\'s avoidable loss'
    else:
        t3 = 'Payback cannot be estimated this month (no leaking traps)'
    _title(s3, t3)
    inv_label = 'one-time total' if summary.get('investment_type') == 'one_time' else 'monthly rental'
    _textbox(s3, MARGIN, Inches(1.85), CONTENT_W, Inches(0.4),
             f'Based on a {_fmt_rs(summary["investment"])} investment ({inv_label}) and this month\'s avoidable-loss run-rate.',
             size=13, color=SAGE_GREY)

    big_w = Inches(3.4)
    _kpi_card(s3, MARGIN, Inches(2.55), big_w, Inches(1.65),
              (f'{pb:.1f} months' if pb else f'{summary["roi_x"]:.1f}x' if summary.get('roi_x') else '—'),
              'estimated payback period' if pb else 'ROI multiple', big_size=36, dark=True)
    small_w = int((CONTENT_W - big_w - 3 * gap) / 3)
    tiles3 = [
        (_fmt_rs(summary['investment']), f'investment ({inv_label})', SAGE_GREEN),
        (_fmt_rs(summary['avoidable_loss_30day']), 'avoidable loss / month', TERRACOTTA),
        (str(summary['traps_flagged']), 'traps flagged this month', AMBER),
    ]
    x = MARGIN + big_w + gap
    for big, small, accent in tiles3:
        _kpi_card(s3, x, Inches(2.55), small_w, Inches(1.65), big, small, accent=accent, big_size=26)
        x += small_w + gap

    caption_top = Inches(4.6)
    if summary.get('investment_type') == 'one_time' and summary.get('avoidable_loss_30day'):
        _section_label(s3, MARGIN, Inches(4.45), 'Cumulative savings vs investment — 12-month projection (₹ Lakh)',
                       width=Inches(10))
        _add_cumulative_savings_chart(s3, MARGIN, Inches(4.75), CONTENT_W, Inches(1.95),
                                      summary['avoidable_loss_30day'], summary['investment'])
        caption_top = Inches(6.78)
    if not investment_confirmed:
        _textbox(s3, MARGIN, caption_top, CONTENT_W, Inches(0.3),
                 '⚠ Investment figure shown is a placeholder/default — confirm the client\'s actual '
                 'contracted amount before sharing this deck externally.', size=10.5, color=ALERT_RED)
    _footer(s3, client_name, 3, total_pages)

    # ============ Slide 4: Traps needing attention ============
    s4 = _blank_slide(prs)
    _header(s4, 'Traps needing attention')
    if top_traps:
        _title(s4, f'{len(top_traps)} traps account for the bulk of this month\'s loss')
        _textbox(s4, MARGIN, Inches(1.85), CONTENT_W, Inches(0.4),
                 f'Traps with more than {LEAK_HOURS_THRESHOLD} leak hours, out of {summary["traps_flagged"]} flagged — '
                 f'ranked by leak hours, with the recommended next action for each.',
                 size=12.5, color=SAGE_GREY)
        _add_trap_table(s4, MARGIN, Inches(2.5), CONTENT_W, top_traps)
        listed_cost = sum(t['monthly_cost_rs'] for t in top_traps)
        total_cost = summary['steam_lost_tons'] * summary['cost_per_ton']
        if total_cost > 0:
            tbl_bottom = Inches(2.5) + Inches(0.45) + Inches(0.52) * len(top_traps)
            _bullets_box(s4, MARGIN, min(tbl_bottom + Inches(0.3), Inches(6.0)), CONTENT_W, Inches(0.75),
                         'Bottom line', [f'These {len(top_traps)} traps account for {_fmt_rs(listed_cost)} of the '
                                         f'{_fmt_rs(total_cost)} lost this month ({listed_cost / total_cost:.0%}).'],
                         size=11.5)
    else:
        _title(s4, 'No trap needs priority action this month')
        _textbox(s4, MARGIN, Inches(1.9), CONTENT_W, Inches(0.6),
                 f'No trap logged more than {LEAK_HOURS_THRESHOLD} leak hours — SteamGuard will keep watching.',
                 size=14, color=SAGE_GREY)
    _footer(s4, client_name, 4, total_pages)

    # ============ Slide 5: Next steps + thank you ============
    s5 = _blank_slide(prs)
    _header(s5, 'Next steps')
    _title(s5, 'Recommended next steps', width=Inches(7.4))
    y = Inches(2.2)
    for i, (head, body) in enumerate(_next_steps(summary, top_traps), start=1):
        circ = _rect(s5, MARGIN, y, Inches(0.55), Inches(0.55), TERRACOTTA, shape=MSO_SHAPE.OVAL)
        circ.text_frame.text = str(i)
        r = circ.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(16)
        r.font.bold = True
        r.font.color.rgb = WHITE
        r.font.name = FONT
        circ.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        circ.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        _textbox(s5, MARGIN + Inches(0.8), y - Inches(0.02), Inches(6.4), Inches(0.35), head,
                 size=15, bold=True, color=CHARCOAL)
        _textbox(s5, MARGIN + Inches(0.8), y + Inches(0.36), Inches(6.4), Inches(0.7), body,
                 size=12, color=SAGE_GREY, spacing=1.05)
        y += Inches(1.5)

    panel_left = Inches(8.5)
    panel_w = SLIDE_W - MARGIN - panel_left
    _rect(s5, panel_left, Inches(1.3), panel_w, Inches(5.5), TILE_BG, line=TILE_BORDER,
          shape=MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.04
    _textbox(s5, panel_left, Inches(1.6), panel_w, Inches(0.5), 'Thank you', size=28, bold=True,
             color=CHARCOAL, align=PP_ALIGN.CENTER)
    if os.path.exists(FULL_LOGO_PATH):
        lw = Inches(1.9)
        s5.shapes.add_picture(FULL_LOGO_PATH, panel_left + (panel_w - lw) // 2, Inches(2.4), width=lw)
    _textbox(s5, panel_left + Inches(0.3), Inches(5.2), panel_w - Inches(0.6), Inches(0.7),
             'Efficiency through Innovation delivered at Alphacore Technologies Pvt Ltd',
             size=12, italic=True, color=SAGE_GREY, align=PP_ALIGN.CENTER)
    _textbox(s5, panel_left + Inches(0.3), Inches(6.0), panel_w - Inches(0.6), Inches(0.25),
             'SteamGuard™ · Online Steam Trap Monitoring', size=10.5, color=CAPTION_GREY, align=PP_ALIGN.CENTER)
    _textbox(s5, panel_left + Inches(0.3), Inches(6.28), panel_w - Inches(0.6), Inches(0.25),
             'www.alphacore.co.in', size=10.5, color=CAPTION_GREY, align=PP_ALIGN.CENTER)
    _footer(s5, client_name, 5, total_pages)

    prs.save(out_path)
    return out_path
