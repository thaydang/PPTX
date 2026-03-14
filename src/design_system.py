"""
Design System cho bài thuyết trình KHTN.
Tuân thủ tiêu chuẩn: font, kích thước chữ, màu sắc, bố cục.
"""

from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from dataclasses import dataclass, field
from typing import Dict


# ──────────────────────────────────────────────
# I. FONT & KÍCH THƯỚC CHỮ (Section II của tiêu chuẩn)
# ──────────────────────────────────────────────
FONT_HEADING = "Arial"
FONT_BODY = "Calibri"

# Kích thước chữ tối thiểu theo tiêu chuẩn
FONT_SIZE_TITLE_LESSON = Pt(42)      # Tiêu đề bài / mục lớn: 40–44 pt
FONT_SIZE_TITLE_SLIDE = Pt(36)       # Tiêu đề slide: 36–40 pt
FONT_SIZE_BODY = Pt(28)              # Nội dung chính: 28–32 pt
FONT_SIZE_CAPTION = Pt(24)           # Bảng / chú thích: 24–28 pt (min 24)
FONT_SIZE_SECTION_LABEL = Pt(48)     # Slide phân đoạn (section divider)

# ⚠ CẤM: chữ < 24 pt
MIN_FONT_SIZE = Pt(24)


# ──────────────────────────────────────────────
# II. MÀU SẮC (Section IV của tiêu chuẩn)
# Tối đa 3 màu chủ đạo + vai trò rõ ràng
# ──────────────────────────────────────────────
@dataclass
class ColorPalette:
    """Bảng màu cho bài thuyết trình."""
    background: RGBColor = field(default_factory=lambda: RGBColor(0xFF, 0xFF, 0xFF))
    text_main: RGBColor = field(default_factory=lambda: RGBColor(0x1F, 0x29, 0x37))
    heading: RGBColor = field(default_factory=lambda: RGBColor(0x0D, 0x47, 0xA1))
    concept: RGBColor = field(default_factory=lambda: RGBColor(0x15, 0x65, 0xC0))
    remember: RGBColor = field(default_factory=lambda: RGBColor(0xC6, 0x28, 0x28))
    example: RGBColor = field(default_factory=lambda: RGBColor(0x2E, 0x7D, 0x32))
    question: RGBColor = field(default_factory=lambda: RGBColor(0x6A, 0x1B, 0x9A))
    accent: RGBColor = field(default_factory=lambda: RGBColor(0x0D, 0x47, 0xA1))
    white: RGBColor = field(default_factory=lambda: RGBColor(0xFF, 0xFF, 0xFF))
    light_bg: RGBColor = field(default_factory=lambda: RGBColor(0xE3, 0xF2, 0xFD))
    dark_bg: RGBColor = field(default_factory=lambda: RGBColor(0x0D, 0x47, 0xA1))


# Bảng màu mặc định (KHTN)
PALETTE_KHTN = ColorPalette()

# Bảng màu thay thế
PALETTE_WARM = ColorPalette(
    heading=RGBColor(0xE6, 0x51, 0x00),
    concept=RGBColor(0xEF, 0x6C, 0x00),
    accent=RGBColor(0xE6, 0x51, 0x00),
    light_bg=RGBColor(0xFF, 0xF3, 0xE0),
    dark_bg=RGBColor(0xBF, 0x36, 0x0C),
)


# ──────────────────────────────────────────────
# III. BỐ CỤC SLIDE (Section III — 3 lớp thông tin)
# Slide 16:9 = 10" × 5.625"
# ──────────────────────────────────────────────
SLIDE_WIDTH = Inches(10)
SLIDE_HEIGHT = Inches(5.625)

# Margins
MARGIN_LEFT = Inches(0.6)
MARGIN_RIGHT = Inches(0.6)
MARGIN_TOP = Inches(0.4)
MARGIN_BOTTOM = Inches(0.3)

# Vùng nội dung (content area)
CONTENT_WIDTH = SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT  # ~8.8"
CONTENT_TOP = Inches(1.3)   # Dưới tiêu đề
CONTENT_HEIGHT = Inches(3.8)

# Tiêu đề slide
TITLE_LEFT = MARGIN_LEFT
TITLE_TOP = MARGIN_TOP
TITLE_WIDTH = CONTENT_WIDTH
TITLE_HEIGHT = Inches(0.8)


# ──────────────────────────────────────────────
# IV. BẢNG (Section VI)
# ──────────────────────────────────────────────
TABLE_MAX_ROWS = 5
TABLE_HEADER_COLOR = RGBColor(0x0D, 0x47, 0xA1)
TABLE_HEADER_TEXT_COLOR = RGBColor(0xFF, 0xFF, 0xFF)
TABLE_BORDER_COLOR = RGBColor(0xBD, 0xBD, 0xBD)
TABLE_ZEBRA_COLOR = RGBColor(0xE3, 0xF2, 0xFD)


# ──────────────────────────────────────────────
# V. CẤU TRÚC BÀI HỌC (Section VII)
# Khởi động → Hình thành → Luyện tập → Vận dụng → Tự học
# ──────────────────────────────────────────────
LESSON_SECTIONS = [
    "Khởi động",
    "Hình thành kiến thức",
    "Luyện tập",
    "Vận dụng",
    "Tự học / Mở rộng",
]
