#!/usr/bin/env python3
"""
Tạo bài thuyết trình KHTN mẫu — Chủ đề: Acid - Base (Hóa học 8).

Minh họa đầy đủ workflow:
  Khởi động → Hình thành kiến thức → Luyện tập → Vận dụng → Tự học

Chạy:
  source .venv/bin/activate
  python main.py
"""

import os
from src.slide_builder import (
    create_presentation,
    add_title_slide,
    add_section_divider,
    add_content_slide,
    add_concept_slide,
    add_remember_slide,
    add_example_slide,
    add_question_slide,
    add_table_slide,
    add_closing_slide,
)


def build_demo_lesson():
    """Tạo bài thuyết trình mẫu: Acid - Base."""
    prs = create_presentation()

    # ─── SLIDE 1: Tiêu đề bài ───
    add_title_slide(
        prs,
        title="ACID - BASE",
        subtitle="Khoa học Tự nhiên 8 — Chương: Hợp chất vô cơ",
    )

    # ─── SECTION: Khởi động ───
    add_section_divider(prs, "Khởi động", section_number="I")

    add_question_slide(
        prs,
        question="Nước chanh có vị chua — vì sao?",
        options=[
            "Vì chứa đường",
            "Vì chứa acid citric",
            "Vì chứa muối",
            "Vì chứa nước",
        ],
    )

    # ─── SECTION: Hình thành kiến thức ───
    add_section_divider(prs, "Hình thành kiến thức", section_number="II")

    add_concept_slide(
        prs,
        title="Acid là gì?",
        concept="Acid là hợp chất khi tan trong nước tạo ion H\u207a",
        explanation="Acid gồm: nguyên tử H liên kết với gốc acid.\n"
                    "Ví dụ: HCl, H\u2082SO\u2084, HNO\u2083",
    )

    add_concept_slide(
        prs,
        title="Base là gì?",
        concept="Base là hợp chất khi tan trong nước tạo ion OH\u207b",
        explanation="Base gồm: nguyên tử kim loại liên kết với nhóm OH.\n"
                    "Ví dụ: NaOH, Ca(OH)\u2082, KOH",
    )

    add_table_slide(
        prs,
        title="So sánh Acid và Base",
        headers=["Đặc điểm", "Acid", "Base"],
        rows=[
            ["Ion tạo ra", "H\u207a", "OH\u207b"],
            ["Quỳ tím", "Đỏ", "Xanh"],
            ["Vị (không nếm!)", "Chua", "Đắng, nhờn"],
            ["Ví dụ", "HCl, H\u2082SO\u2084", "NaOH, Ca(OH)\u2082"],
        ],
    )

    # ─── SECTION: Luyện tập ───
    add_section_divider(prs, "Luyện tập", section_number="III")

    add_example_slide(
        prs,
        title="Ví dụ: Nhận biết Acid",
        example_text="Cho quỳ tím vào dung dịch HCl:\n"
                     "Quỳ tím chuyển đỏ → Dung dịch là Acid",
        note="Quan sát: Màu quỳ tím là dấu hiệu nhận biết nhanh.",
    )

    add_question_slide(
        prs,
        question="Chất nào sau đây là Base?",
        options=[
            "HCl",
            "NaOH",
            "NaCl",
            "H\u2082O",
        ],
    )

    # ─── SECTION: Vận dụng ───
    add_section_divider(prs, "Vận dụng", section_number="IV")

    add_content_slide(
        prs,
        title="Acid - Base trong đời sống",
        bullets=[
            "Acid citric: có trong nước chanh, cam",
            "Acid acetic: thành phần chính của giấm ăn",
            "NaOH: dùng trong sản xuất xà phòng",
            "Ca(OH)\u2082: dùng để khử chua đất trồng",
        ],
    )

    # ─── SECTION: Ghi nhớ + Tổng kết ───
    add_section_divider(prs, "Tự học / Mở rộng", section_number="V")

    add_remember_slide(
        prs,
        title="Ghi nhớ",
        points=[
            "Acid tạo ion H\u207a — làm quỳ tím hóa đỏ",
            "Base tạo ion OH\u207b — làm quỳ tím hóa xanh",
            "Không được nếm hóa chất để nhận biết!",
        ],
    )

    add_closing_slide(
        prs,
        title="Tổng kết bài học",
        summary_points=[
            "Acid: hợp chất tạo H\u207a, quỳ tím hóa đỏ",
            "Base: hợp chất tạo OH\u207b, quỳ tím hóa xanh",
            "Nhận biết bằng chất chỉ thị (quỳ tím)",
            "Bài tập về nhà: SGK trang 42, bài 1-5",
        ],
    )

    # ─── Lưu file ───
    os.makedirs("output", exist_ok=True)
    output_path = "output/acid_base_demo.pptx"
    prs.save(output_path)
    print(f"Da tao thanh cong: {output_path}")
    return output_path


if __name__ == "__main__":
    build_demo_lesson()
