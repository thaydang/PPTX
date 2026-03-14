"""
Slide Builder — Tạo các loại slide theo chuẩn giáo dục KHTN.

Mỗi hàm tạo 1 loại slide, tuân thủ:
- 3 lớp thông tin (tiêu đề / nội dung / hỗ trợ)
- Kích thước chữ >= 24pt
- Tối đa 3 màu chủ đạo
- 1 slide = 1 ý chính
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

from src.design_system import (
    FONT_HEADING, FONT_BODY,
    FONT_SIZE_TITLE_LESSON, FONT_SIZE_TITLE_SLIDE,
    FONT_SIZE_BODY, FONT_SIZE_CAPTION, FONT_SIZE_SECTION_LABEL,
    PALETTE_KHTN, ColorPalette,
    MARGIN_LEFT, MARGIN_TOP, MARGIN_RIGHT, MARGIN_BOTTOM,
    CONTENT_WIDTH, CONTENT_TOP, CONTENT_HEIGHT,
    TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
    TABLE_HEADER_COLOR, TABLE_HEADER_TEXT_COLOR,
    TABLE_BORDER_COLOR, TABLE_ZEBRA_COLOR, TABLE_MAX_ROWS,
    LESSON_SECTIONS,
)


def _set_font(run, name, size, color, bold=False, italic=False):
    """Thiết lập font cho một run."""
    run.font.name = name
    run.font.size = size
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic


def _add_textbox(slide, left, top, width, height, text, font_name, font_size,
                 color, bold=False, italic=False, alignment=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    """Thêm textbox vào slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    # Vertical alignment
    bodyPr = tf.paragraphs[0]._p.getparent().find(qn('a:bodyPr'))
    if bodyPr is not None:
        anchor_map = {
            MSO_ANCHOR.TOP: 't',
            MSO_ANCHOR.MIDDLE: 'ctr',
            MSO_ANCHOR.BOTTOM: 'b',
        }
        bodyPr.set('anchor', anchor_map.get(anchor, 't'))

    p = tf.paragraphs[0]
    p.alignment = alignment
    run = p.add_run()
    run.text = text
    _set_font(run, font_name, font_size, color, bold, italic)
    return txBox


def _add_shape_bg(slide, left, top, width, height, fill_color):
    """Thêm hình chữ nhật làm background."""
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


# ══════════════════════════════════════════════
# CÁC LOẠI SLIDE
# ══════════════════════════════════════════════

def add_title_slide(prs, title, subtitle="", palette=PALETTE_KHTN):
    """
    Slide tiêu đề bài học — nền đậm, chữ trắng, căn giữa.
    Dùng cho slide đầu tiên của bài.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    # Nền đậm
    _add_shape_bg(slide, Inches(0), Inches(0), Inches(10), Inches(5.625), palette.dark_bg)

    # Tiêu đề bài
    _add_textbox(
        slide, Inches(1), Inches(1.5), Inches(8), Inches(1.5),
        title, FONT_HEADING, FONT_SIZE_TITLE_LESSON,
        palette.white, bold=True,
        alignment=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    # Phụ đề
    if subtitle:
        _add_textbox(
            slide, Inches(1), Inches(3.2), Inches(8), Inches(0.8),
            subtitle, FONT_BODY, FONT_SIZE_BODY,
            palette.white, alignment=PP_ALIGN.CENTER,
        )
    return slide


def add_section_divider(prs, section_name, section_number=None, palette=PALETTE_KHTN):
    """
    Slide phân đoạn (Section divider).
    Chỉ hiển thị tên mục — giúp HS nhận diện cấu trúc bài.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Nền nhạt
    _add_shape_bg(slide, Inches(0), Inches(0), Inches(10), Inches(5.625), palette.light_bg)

    # Số mục (nếu có)
    label = f"{section_number}. {section_name}" if section_number else section_name
    _add_textbox(
        slide, Inches(1), Inches(1.8), Inches(8), Inches(2),
        label, FONT_HEADING, FONT_SIZE_SECTION_LABEL,
        palette.accent, bold=True,
        alignment=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )
    return slide


def add_content_slide(prs, title, bullets, palette=PALETTE_KHTN):
    """
    Slide nội dung chính — 3 lớp: tiêu đề / bullet points / khoảng trắng.
    Mỗi bullet = 1 dòng ngắn, rõ.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Lớp 1: Tiêu đề
    _add_textbox(
        slide, TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.heading, bold=True,
    )

    # Đường kẻ accent dưới tiêu đề
    _add_shape_bg(slide, TITLE_LEFT, Inches(1.15), Inches(2), Inches(0.04), palette.accent)

    # Lớp 2: Nội dung bullet
    txBox = slide.shapes.add_textbox(MARGIN_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_HEIGHT)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        p.level = 0

        # Bullet marker
        run_bullet = p.add_run()
        run_bullet.text = "\u2022  "
        _set_font(run_bullet, FONT_BODY, FONT_SIZE_BODY, palette.accent, bold=True)

        # Nội dung
        run_text = p.add_run()
        run_text.text = bullet
        _set_font(run_text, FONT_BODY, FONT_SIZE_BODY, palette.text_main)

    return slide


def add_concept_slide(prs, title, concept, explanation="", palette=PALETTE_KHTN):
    """
    Slide khái niệm — nổi bật khái niệm với box màu.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Tiêu đề
    _add_textbox(
        slide, TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.heading, bold=True,
    )

    # Box khái niệm (nền nhạt)
    box_top = Inches(1.5)
    box_height = Inches(1.5)
    _add_shape_bg(slide, Inches(0.8), box_top, Inches(8.4), box_height, palette.light_bg)

    _add_textbox(
        slide, Inches(1.2), Inches(1.7), Inches(7.6), Inches(1.1),
        concept, FONT_BODY, Pt(30),
        palette.concept, bold=True,
        alignment=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    # Giải thích (nếu có)
    if explanation:
        _add_textbox(
            slide, MARGIN_LEFT, Inches(3.3), CONTENT_WIDTH, Inches(1.8),
            explanation, FONT_BODY, FONT_SIZE_BODY,
            palette.text_main,
        )
    return slide


def add_remember_slide(prs, title, points, palette=PALETTE_KHTN):
    """
    Slide ghi nhớ — các điểm quan trọng cần nhớ, chữ đỏ sẫm.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Tiêu đề
    _add_textbox(
        slide, TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.remember, bold=True,
    )

    # Nội dung ghi nhớ
    txBox = slide.shapes.add_textbox(MARGIN_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_HEIGHT)
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, point in enumerate(points):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)

        run = p.add_run()
        run.text = f"\u2b50  {point}"
        _set_font(run, FONT_BODY, FONT_SIZE_BODY, palette.remember, bold=True)

    return slide


def add_example_slide(prs, title, example_text, note="", palette=PALETTE_KHTN):
    """
    Slide ví dụ — minh họa bằng ví dụ cụ thể, chữ xanh lá.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Tiêu đề
    _add_textbox(
        slide, TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.heading, bold=True,
    )

    # Box ví dụ
    box_top = Inches(1.5)
    _add_shape_bg(slide, Inches(0.8), box_top, Inches(8.4), Inches(2), RGBColor(0xE8, 0xF5, 0xE9))

    _add_textbox(
        slide, Inches(1.2), Inches(1.7), Inches(7.6), Inches(1.6),
        example_text, FONT_BODY, FONT_SIZE_BODY,
        palette.example, bold=False,
        alignment=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE,
    )

    # Ghi chú
    if note:
        _add_textbox(
            slide, MARGIN_LEFT, Inches(3.8), CONTENT_WIDTH, Inches(1),
            note, FONT_BODY, FONT_SIZE_CAPTION,
            palette.text_main, italic=True,
        )
    return slide


def add_question_slide(prs, question, options=None, palette=PALETTE_KHTN):
    """
    Slide câu hỏi — kích thích tư duy, thảo luận.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Nền nhạt tím
    _add_shape_bg(slide, Inches(0), Inches(0), Inches(10), Inches(5.625),
                  RGBColor(0xF3, 0xE5, 0xF5))

    # Câu hỏi
    _add_textbox(
        slide, Inches(1), Inches(0.8), Inches(8), Inches(1.5),
        question, FONT_HEADING, Pt(32),
        palette.question, bold=True,
        alignment=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    # Các lựa chọn (nếu có)
    if options:
        txBox = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(2.5))
        tf = txBox.text_frame
        tf.word_wrap = True

        for i, opt in enumerate(options):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(10)
            run = p.add_run()
            run.text = f"{chr(65 + i)}.  {opt}"
            _set_font(run, FONT_BODY, FONT_SIZE_BODY, palette.text_main)

    return slide


def add_table_slide(prs, title, headers, rows, palette=PALETTE_KHTN):
    """
    Slide có bảng — tối đa 5 hàng, header tô màu, zebra rows.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Tiêu đề
    _add_textbox(
        slide, TITLE_LEFT, TITLE_TOP, TITLE_WIDTH, TITLE_HEIGHT,
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.heading, bold=True,
    )

    # Giới hạn số hàng
    display_rows = rows[:TABLE_MAX_ROWS]
    n_rows = len(display_rows) + 1  # +1 for header
    n_cols = len(headers)

    table_left = MARGIN_LEFT
    table_top = CONTENT_TOP
    table_width = CONTENT_WIDTH
    row_height = Inches(0.55)
    table_height = row_height * n_rows

    table_shape = slide.shapes.add_table(n_rows, n_cols, table_left, table_top,
                                         table_width, table_height)
    table = table_shape.table

    # Header row
    for j, header in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = header
        for paragraph in cell.text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.CENTER
            for run in paragraph.runs:
                _set_font(run, FONT_BODY, FONT_SIZE_CAPTION,
                          TABLE_HEADER_TEXT_COLOR, bold=True)
        cell.fill.solid()
        cell.fill.fore_color.rgb = TABLE_HEADER_COLOR

    # Data rows
    for i, row in enumerate(display_rows):
        for j, value in enumerate(row):
            cell = table.cell(i + 1, j)
            cell.text = str(value)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.LEFT
                for run in paragraph.runs:
                    _set_font(run, FONT_BODY, FONT_SIZE_CAPTION, palette.text_main)
            # Zebra striping
            if i % 2 == 1:
                cell.fill.solid()
                cell.fill.fore_color.rgb = TABLE_ZEBRA_COLOR

    return slide


def add_closing_slide(prs, title="Tổng kết", summary_points=None, palette=PALETTE_KHTN):
    """
    Slide kết thúc — tổng kết bài học.
    """
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Nền đậm
    _add_shape_bg(slide, Inches(0), Inches(0), Inches(10), Inches(5.625), palette.dark_bg)

    # Tiêu đề
    _add_textbox(
        slide, Inches(1), Inches(0.5), Inches(8), Inches(1),
        title, FONT_HEADING, FONT_SIZE_TITLE_SLIDE,
        palette.white, bold=True,
        alignment=PP_ALIGN.CENTER,
    )

    # Tóm tắt
    if summary_points:
        txBox = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(3))
        tf = txBox.text_frame
        tf.word_wrap = True

        for i, point in enumerate(summary_points):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            p.space_after = Pt(8)
            run = p.add_run()
            run.text = f"\u2714  {point}"
            _set_font(run, FONT_BODY, FONT_SIZE_BODY, palette.white)

    return slide


def create_presentation():
    """Tạo đối tượng Presentation với tỷ lệ 16:9."""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(5.625)
    return prs
