from io import BytesIO
from pathlib import Path

import docx
import docx.enum.table as table_enum
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Mm, Pt, RGBColor
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont, ImageOps

import word_doc.colors as COLORS
import word_doc.helpers as helpers
from word_doc.helpers import A5PageDimensions, HardcoverCoverDimensions


class JournalGenerator:
    def __init__(self):
        self.journal = docx.Document()
        self.setup_pages()
        self.setup_style()

    def setup_pages(self):
        # Page setup - A5 with balanced margins
        for section in self.journal.sections:
            section.page_width = Mm(A5PageDimensions.WIDTH_MM)
            section.page_height = Mm(A5PageDimensions.HEIGHT_MM)
            section.top_margin = Mm(A5PageDimensions.TOP_MARGIN_MM)
            section.bottom_margin = Mm(A5PageDimensions.BOTTOM_MARGIN_MM)
            section.left_margin = Mm(A5PageDimensions.LEFT_MARGIN_MM)
            section.right_margin = Mm(A5PageDimensions.RIGHT_MARGIN_MM)

    def setup_style(self):
        # Set default Normal font
        style_normal = self.journal.styles["Normal"]
        style_normal.font.name = "Georgia"
        style_normal.font.size = Pt(11)
        style_normal.font.color.rgb = COLORS.CHARCOAL

    def add_hardcover_cover_pages(self, image_path: Path):
        """Create separate front, back, and spine pages for a hardcover cover."""
        image_file = Path(image_path).expanduser()

        if not image_file.exists():
            raise FileNotFoundError(f"Image not found: {image_file}")

        if image_file.suffix.lower() not in {".jpg", ".jpeg"}:
            raise ValueError("Only JPG/JPEG images are supported.")

        with Image.open(image_file) as source:
            if source.format not in {"JPEG", "JPG"}:
                raise ValueError("The selected file is not a valid JPG image.")
            front_art = source.convert("RGB")

        canvas_dpi = 300
        panel_width_in = A5PageDimensions.WIDTH_MM / 25.4
        cover_height_in = A5PageDimensions.HEIGHT_MM / 25.4
        panel_width_px = round(panel_width_in * canvas_dpi)
        spine_width_px = round(HardcoverCoverDimensions.SPINE_PAGE_WIDTH_IN * canvas_dpi)
        canvas_height_px = round(cover_height_in * canvas_dpi)
        spine_page_height_in = HardcoverCoverDimensions.PAGE_HEIGHT_IN
        spine_page_height_px = round(spine_page_height_in * canvas_dpi)
        spine_trim_height_px = canvas_height_px
        background_color = (232, 223, 216)
        base = Image.new("RGB", (panel_width_px, spine_page_height_px), background_color)
        noise = Image.effect_noise(base.size, 13)
        textured_background = Image.merge(
            "RGB",
            tuple(ImageChops.add(channel, noise, offset=-128) for channel in base.split()),
        )
        cover_background = textured_background.crop((0, 0, panel_width_px, canvas_height_px))
        front_page = cover_background.copy()

        front_panel_size = (panel_width_px, canvas_height_px)
        fitted_art = ImageOps.contain(
            front_art,
            front_panel_size,
            method=Image.Resampling.LANCZOS,
        )
        fitted_art = fitted_art.filter(
            ImageFilter.UnsharpMask(radius=1.5, percent=125, threshold=3)
        )
        art_position = (
            (front_panel_size[0] - fitted_art.width) // 2,
            (front_panel_size[1] - fitted_art.height) // 2,
        )
        feather_px = round(HardcoverCoverDimensions.FRONT_EDGE_FEATHER_IN * canvas_dpi)
        art_width, art_height = fitted_art.size
        horizontal_mask = Image.new("L", (art_width, 1))
        horizontal_mask.putdata(
            [
                min(255, round(255 * min(x, art_width - 1 - x) / feather_px))
                for x in range(art_width)
            ]
        )
        vertical_mask = Image.new("L", (1, art_height))
        vertical_mask.putdata(
            [
                min(255, round(255 * min(y, art_height - 1 - y) / feather_px))
                for y in range(art_height)
            ]
        )
        alpha_mask = ImageChops.darker(
            horizontal_mask.resize(fitted_art.size),
            vertical_mask.resize(fitted_art.size),
        )
        front_page.paste(
            fitted_art,
            art_position,
            alpha_mask,
        )

        spine_page = textured_background.crop((0, 0, spine_width_px, spine_page_height_px))
        spine_text = ""
        if spine_text:
            font_path = r"C:\Windows\Fonts\georgiab.ttf"
            reference_font = ImageFont.truetype(font_path, 100)
            reference_bbox = reference_font.getbbox(spine_text)
            reference_width = (reference_bbox[2] - reference_bbox[0]) + 1
            reference_height = (reference_bbox[3] - reference_bbox[1]) + 1
            font_size = int(
                min(
                    spine_width_px * 0.8 / reference_height,
                    spine_trim_height_px * 0.8 / reference_width,
                )
                * 100
            )
            spine_font = ImageFont.truetype(font_path, font_size)
            text_bbox = spine_font.getbbox(spine_text)
            text_image = Image.new(
                "RGBA",
                (text_bbox[2] - text_bbox[0], text_bbox[3] - text_bbox[1]),
                (0, 0, 0, 0),
            )
            ImageDraw.Draw(text_image).text(
                (-text_bbox[0], -text_bbox[1]),
                spine_text,
                font=spine_font,
                fill=(45, 49, 46, 255),
            )
            rotated_text = text_image.rotate(90, expand=True)
            spine_page.paste(
                rotated_text,
                (
                    (spine_width_px - rotated_text.width) // 2,
                    (canvas_height_px - rotated_text.height) // 2,
                ),
                rotated_text,
            )

        cover_pages = (
            (front_page, panel_width_in, cover_height_in),
            (cover_background.copy(), panel_width_in, cover_height_in),
            (
                spine_page,
                HardcoverCoverDimensions.SPINE_PAGE_WIDTH_IN,
                spine_page_height_in,
            ),
        )
        for index, (page_image, page_width_in, page_height_in) in enumerate(cover_pages):
            page_section = (
                self.journal.sections[-1]
                if index == 0
                else self.journal.add_section(WD_SECTION.NEW_PAGE)
            )
            page_section.page_width = Inches(page_width_in)
            page_section.page_height = Inches(page_height_in)
            page_section.top_margin = Mm(0)
            page_section.bottom_margin = Mm(0)
            page_section.left_margin = Mm(0)
            page_section.right_margin = Mm(0)

            image_stream = BytesIO()
            page_image.save(image_stream, format="PNG", dpi=(canvas_dpi, canvas_dpi))
            image_stream.seek(0)

            paragraph = self.journal.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1
            paragraph.add_run().add_picture(
                image_stream,
                width=Inches(page_width_in),
                height=Inches(page_height_in),
            )

        body_section = self.journal.add_section(WD_SECTION.NEW_PAGE)
        body_section.page_width = Mm(A5PageDimensions.WIDTH_MM)
        body_section.page_height = Mm(A5PageDimensions.HEIGHT_MM)
        body_section.top_margin = Mm(A5PageDimensions.TOP_MARGIN_MM)
        body_section.bottom_margin = Mm(A5PageDimensions.BOTTOM_MARGIN_MM)
        body_section.left_margin = Mm(A5PageDimensions.LEFT_MARGIN_MM)
        body_section.right_margin = Mm(A5PageDimensions.RIGHT_MARGIN_MM)

    def add_new_section(
        self, left: int = 10, right: int = 10, top: int = 10, bottom: int = 10
    ) -> docx.section.Section:
        section = self.journal.add_section()
        section.left_margin = Mm(left)
        section.right_margin = Mm(right)
        section.top_margin = Mm(top)
        section.bottom_margin = Mm(bottom)
        return section

    def add_cover_page(self):
        p_spacer = self.journal.add_paragraph()
        p_spacer.paragraph_format.space_before = Pt(50)

        # Decorative Top Accent Line
        p_top_line = self.journal.add_paragraph()
        p_top_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_line = p_top_line.add_run("—  ✦  —")
        r_line.font.name = "Georgia"
        r_line.font.size = Pt(14)
        r_line.font.color.rgb = RGBColor(197, 168, 128)

        # Quote Box on Cover
        quote_tbl = self.journal.add_table(rows=1, cols=1)
        quote_tbl.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        q_cell = quote_tbl.cell(0, 0)
        q_cell.width = Inches(5.4)
        helpers.set_cell_background(q_cell, COLORS.HEX_CREAM)
        helpers.set_cell_margins(q_cell, top=220, bottom=220, left=280, right=280)
        helpers.set_table_borders(quote_tbl, color=COLORS.HEX_GOLD_ACCENT, sz="6")

        qp = q_cell.paragraphs[0]
        qp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        qp.paragraph_format.space_after = Pt(6)
        qr = qp.add_run(
            """“I saw a muskrat come out of a hole in the ice ... While I am looking at him, I am thinking what he is thinking of me. He is a different sort of man, that's all.”"""
        )
        qr.font.name = "Georgia"
        qr.font.size = Pt(11.5)
        qr.font.italic = True
        qr.font.color.rgb = COLORS.CHARCOAL

        qp2 = q_cell.add_paragraph()
        qp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        qp2.paragraph_format.space_before = Pt(0)
        qp2.paragraph_format.space_after = Pt(0)
        qr2 = qp2.add_run("— Sir Henry David Thoreau")
        qr2.font.name = "Calibri"
        qr2.font.size = Pt(10)
        qr2.font.color.rgb = COLORS.SAGE_DARK

        # Owner / Date Block at Bottom of Cover
        p_bot_spacer = self.journal.add_paragraph()
        p_bot_spacer.paragraph_format.space_before = Pt(130)

        meta_tbl = self.journal.add_table(rows=2, cols=2)
        meta_tbl.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        meta_fields = ["THIS JOURNAL BELONGS TO:", "DATE STARTED:"]
        for index, label in enumerate(meta_fields):
            row = meta_tbl.rows[index]
            row.height = Pt(28)
            c0, c1 = row.cells[0], row.cells[1]
            c0.width = Mm(A5PageDimensions.WIDTH_MM / 2 - 15)
            c1.width = Mm(A5PageDimensions.WIDTH_MM / 2 - 15)
            c0.vertical_alignment = table_enum.WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
            c1.vertical_alignment = table_enum.WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
            helpers.set_cell_bottom_border_only(c1, color=COLORS.HEX_BORDER, sz="4")

            p0 = c0.paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p0.paragraph_format.space_before = Pt(0)
            p0.paragraph_format.space_after = Pt(0)
            r0 = p0.add_run(label)
            r0.font.name = "Calibri"
            r0.font.size = Pt(9.5)
            r0.font.bold = True
            r0.font.color.rgb = COLORS.SAGE_DARK

        self.journal.add_page_break()

    def add_goal_setting_page(self):
        section = self.add_new_section()

        p_h2 = self.journal.add_paragraph()
        p_h2.paragraph_format.space_after = Pt(4)
        r_h2 = p_h2.add_run("INTENTIONAL GOAL-SETTING & VISION")
        r_h2.font.name = "Georgia"
        r_h2.font.size = Pt(18)
        r_h2.font.bold = True
        r_h2.font.color.rgb = COLORS.SAGE_DARK

        p_intro = self.journal.add_paragraph()
        p_intro.paragraph_format.space_after = Pt(12)
        r_intro = p_intro.add_run(
            "Mindful goal-setting focuses less on rigid outcomes and more on how you wish to feel, show up, and grow. "
            "Use this customizable template to anchor your intentions before diving into your daily pages. "
            "Tip: Duplicate the Daily Practice pages as needed in Word."
        )
        r_intro.font.size = Pt(10)
        r_intro.font.color.rgb = COLORS.MUTED_GRAY

        # Core Values & Word of the Season Box
        val_tbl = self.journal.add_table(rows=1, cols=2)
        val_tbl.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        helpers.set_table_borders(val_tbl, color=COLORS.HEX_BORDER, sz="4")

        c_left, c_right = val_tbl.rows[0].cells[0], val_tbl.rows[0].cells[1]
        c_left.width = Inches(3.4)
        c_right.width = Inches(3.4)
        helpers.set_cell_background(c_left, COLORS.HEX_CREAM)
        helpers.set_cell_background(c_right, COLORS.HEX_CREAM)
        helpers.set_cell_margins(c_left, top=140, bottom=140, left=160, right=160)
        helpers.set_cell_margins(c_right, top=140, bottom=140, left=160, right=160)

        pl = c_left.paragraphs[0]
        pl.paragraph_format.space_after = Pt(6)
        rl = pl.add_run("MY WORD OR THEME FOR THIS SEASON")
        rl.font.name = "Calibri"
        rl.font.size = Pt(10)
        rl.font.bold = True
        rl.font.color.rgb = COLORS.SAGE_DARK

        pl2 = c_left.add_paragraph()
        rl2 = pl2.add_run(
            "[e.g., Stillness, Balance, Courage, Presence]\n\nWhy this resonates with me right now:\n"
        )
        rl2.font.size = Pt(9.5)
        rl2.font.italic = True
        rl2.font.color.rgb = COLORS.MUTED_GRAY

        pr = c_right.paragraphs[0]
        pr.paragraph_format.space_after = Pt(6)
        rr = pr.add_run("CORE VALUES TO HONOR")
        rr.font.name = "Calibri"
        rr.font.size = Pt(10)
        rr.font.bold = True
        rr.font.color.rgb = COLORS.SAGE_DARK

        pr2 = c_right.add_paragraph()
        rr2 = pr2.add_run(
            "1. [Value 1 — e.g., Authenticity]\n2. [Value 2 — e.g., Compassion]\n3. [Value 3 — e.g., Curiosity]\n4. [Value 4 — e.g., Rest]"
        )
        rr2.font.size = Pt(9.5)
        rr2.font.color.rgb = COLORS.CHARCOAL

        # Mindful Goal Matrix Table
        helpers.add_section_heading(
            self.journal,
            "Mindful Goal Pillars",
            "Define 1–2 meaningful intentions across key areas of your life.",
        )

        goal_tbl = self.journal.add_table(rows=5, cols=3)
        goal_tbl.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        helpers.set_table_borders(goal_tbl, color=COLORS.HEX_BORDER, sz="4")

        headers = ["LIFE PILLAR", "MY INTENTION / GOAL", "SMALL MINDFUL STEP THIS WEEK"]
        col_widths = [Inches(1.6), Inches(2.7), Inches(2.5)]

        hdr_row = goal_tbl.rows[0]
        hdr_row.height = Pt(26)
        for i, h_text in enumerate(headers):
            cell = hdr_row.cells[i]
            cell.width = col_widths[i]
            helpers.set_cell_background(cell, COLORS.HEX_SAGE_LIGHT)
            helpers.set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
            cell.vertical_alignment = table_enum.WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(h_text)
            r.font.name = "Calibri"
            r.font.size = Pt(9.5)
            r.font.bold = True
            r.font.color.rgb = COLORS.SAGE_DARK

        pillars = [
            (
                "Mind & Emotional Well-being",
                "[e.g., Cultivate calm mornings without screens]",
                "[e.g., 10 mins of quiet breathing before checking phone]",
            ),
            (
                "Body & Physical Vitality",
                "[e.g., Move with joy and listen to energy cues]",
                "[e.g., Take a 20-minute outdoor walk 4x this week]",
            ),
            (
                "Relationships & Connection",
                "[e.g., Practice deep, distraction-free listening]",
                "[e.g., Put devices away during dinner conversations]",
            ),
            (
                "Work, Purpose & Creativity",
                "[e.g., Focus on one meaningful task at a time]",
                "[e.g., Block 60 mins of uninterrupted deep work daily]",
            ),
        ]

        for r_idx, (pillar, goal_ex, step_ex) in enumerate(pillars, start=1):
            row = goal_tbl.rows[r_idx]
            row.height = Pt(54)
            vals = [pillar, goal_ex, step_ex]
            for c_idx, val in enumerate(vals):
                cell = row.cells[c_idx]
                cell.width = col_widths[c_idx]
                helpers.set_cell_margins(cell, top=90, bottom=90, left=100, right=100)
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                r = p.add_run(val)
                if c_idx == 0:
                    r.font.name = "Calibri"
                    r.font.size = Pt(10)
                    r.font.bold = True
                    r.font.color.rgb = COLORS.CHARCOAL
                else:
                    r.font.name = "Georgia"
                    r.font.size = Pt(9.5)
                    r.font.italic = True
                    r.font.color.rgb = COLORS.MUTED_GRAY

        # Daily Affirmation Bank
        helpers.add_section_heading(
            self.journal,
            "Personal Affirmation Bank",
            "Keep a rotating list of grounded affirmations you can copy onto your daily pages.",
        )

        aff_tbl = self.journal.add_table(rows=1, cols=1)
        aff_tbl.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        helpers.set_table_borders(aff_tbl, color=COLORS.HEX_BORDER, sz="4")
        ac = aff_tbl.cell(0, 0)
        ac.width = Inches(6.8)
        helpers.set_cell_background(ac, COLORS.HEX_CREAM)
        helpers.set_cell_margins(ac, top=120, bottom=120, left=160, right=160)

        affirmations_list = [
            "•  I release the need to rush; everything meant for me unfolds in its own time.",
            "•  I am allowed to take up space, rest without guilt, and honor my boundaries.",
            "•  I meet this moment with curiosity rather than judgment.",
            "•  [Add your custom affirmation here...]",
            "•  [Add your custom affirmation here...]",
        ]
        for idx, aff in enumerate(affirmations_list):
            p = ac.paragraphs[0] if idx == 0 else ac.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(aff)
            r.font.size = Pt(10)
            r.font.italic = True if "[" in aff else False
            r.font.color.rgb = COLORS.MUTED_GRAY if "[" in aff else COLORS.CHARCOAL

        self.journal.add_page_break()

    def add_identity_page(self):
        section = self.add_new_section()

        # Top Heading Bar
        top_bar = self.journal.add_table(rows=1, cols=1)
        top_bar.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER

        tb_identity = top_bar.rows[0].cells[0]
        tb_identity.width = Inches(6.8)

        p_date = tb_identity.paragraphs[0]
        p_date.paragraph_format.space_after = Pt(0)
        p_date.paragraph_format.space_before = Pt(0)
        p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_d1 = p_date.add_run("SELF-ASSESSMENT")
        r_d1.font.name = "Calibri"
        r_d1.font.bold = True
        r_d1.font.size = Pt(18)
        r_d1.font.color.rgb = COLORS.SAGE_DARK

        helpers.add_section_heading(
            self.journal,
            "Biggest Challenge",
            "Identify your biggest challenge on a day-to-day basis, or something that is on your mind often.",
        )
        helpers.add_writing_lines(self.journal, num_lines=3, line_spacing_pt=18, numbered=False)
        helpers.add_spacer_paragraph(self.journal)

        helpers.add_section_heading(
            self.journal,
            "Identity Statement",
            "Create a statement that remedies the above challenge. Use this statement in this journal, and stick with it until it becomes true.",
        )
        helpers.add_writing_lines(self.journal, num_lines=4, line_spacing_pt=18, numbered=False)
        helpers.add_spacer_paragraph(self.journal)

        helpers.add_section_heading(
            self.journal,
            "Obstacles",
            "What might stop you from writing in this journal (morning / night)?",
        )
        helpers.add_writing_lines(self.journal, num_lines=3, line_spacing_pt=18, numbered=True)
        helpers.add_spacer_paragraph(self.journal)

        helpers.add_section_heading(
            self.journal, "Actions", "What actions can you take to overcome the above obstacles?"
        )
        helpers.add_writing_lines(self.journal, num_lines=3, line_spacing_pt=18, numbered=True)

    def add_mindfulness_page(self):
        section = self.add_new_section()

        # Top Date & Mood Bar
        top_bar = self.journal.add_table(rows=1, cols=2)
        top_bar.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER

        tb_left, tb_right = top_bar.rows[0].cells[0], top_bar.rows[0].cells[1]
        tb_left.width = Inches(3.4)
        tb_right.width = Inches(3.4)

        p_date = tb_left.paragraphs[0]
        p_date.paragraph_format.space_after = Pt(0)
        p_date.paragraph_format.space_before = Pt(0)
        r_d1 = p_date.add_run("DATE: ")
        r_d1.font.name = "Calibri"
        r_d1.font.bold = True
        r_d1.font.size = Pt(11)
        r_d1.font.color.rgb = COLORS.SAGE_DARK

        p_morning = tb_right.paragraphs[0]
        p_morning.paragraph_format.space_after = Pt(0)
        p_morning.paragraph_format.space_before = Pt(0)
        p_morning.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r_morn = p_morning.add_run("☀")
        r_morn.font.name = "Georgia"
        r_morn.font.size = Pt(11)
        r_morn.font.bold = True
        r_morn.font.color.rgb = COLORS.SAGE_DARK
        helpers.add_spacer_paragraph(self.journal)

        # Daily Energy / Mood
        quote_box = self.journal.add_table(rows=1, cols=1)
        quote_box.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        helpers.set_table_borders(quote_box, color=COLORS.HEX_SAGE_LIGHT, sz="6")
        abc = quote_box.cell(0, 0)
        abc.width = Inches(6.8)
        helpers.set_cell_margins(abc, top=100, bottom=100, left=140, right=140)

        p_ab2 = abc.paragraphs[0]
        p_ab2.paragraph_format.space_before = Pt(0)
        p_ab2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_ab2.paragraph_format.space_after = Pt(0)
        r_m1 = p_ab2.add_run("ENERGY\n")
        r_m1.font.name = "Calibri"
        r_m1.font.bold = True
        r_m1.font.size = Pt(11)
        r_m1.font.color.rgb = COLORS.SAGE_DARK
        r_m2 = p_ab2.add_run(
            "☐ Calm   ☐ Energized   ☐ Tired   ☐ Anxious   ☐ Grateful   ☐ Skratty    ☐ Other: ___________"
        )
        r_m2.font.name = "Calibri"
        r_m2.font.size = Pt(9.5)
        r_m2.font.color.rgb = COLORS.CHARCOAL

        # Morning Prompts
        helpers.add_section_heading(self.journal, "Appreciations", "What am I grateful for today?")
        helpers.add_writing_lines(self.journal, num_lines=3, line_spacing_pt=18, numbered=True)

        helpers.add_section_heading(
            self.journal, "Priorities", "What would make today feel fulfilling?"
        )
        helpers.add_writing_lines(self.journal, num_lines=3, line_spacing_pt=18, numbered=True)

        helpers.add_spacer_paragraph(self.journal)

        # Highlights / Evening Section
        evening_box = self.journal.add_table(rows=1, cols=1)
        evening_box.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        evening_box.autofit = False
        evening_width_mm = A5PageDimensions.WIDTH_MM
        evening_content_width_mm = (
            evening_width_mm - A5PageDimensions.LEFT_MARGIN_MM - A5PageDimensions.RIGHT_MARGIN_MM
        )
        evening_width = Mm(evening_width_mm)
        helpers.set_table_width(evening_box, evening_width_mm)
        evening_box.columns[0].width = evening_width
        helpers.set_table_borders(evening_box, val="nil")
        evening_cell = evening_box.cell(0, 0)
        evening_cell.width = evening_width
        helpers.set_cell_margins(
            evening_cell,
            top=0,
            bottom=0,
            left=Mm(A5PageDimensions.LEFT_MARGIN_MM).twips,
            right=Mm(A5PageDimensions.RIGHT_MARGIN_MM).twips,
        )
        empty_paragraph = evening_cell.paragraphs[0]

        helpers.add_section_heading(
            evening_cell,
            "Highlights\t\t\t\t\t\t\t\t             ☾",
            "What brought me happiness and meaning today?",
        )
        evening_cell._tc.remove(empty_paragraph._p)
        evening_cell.paragraphs[0].paragraph_format.space_before = Pt(0)
        evening_cell.paragraphs[0].paragraph_format.space_after = Pt(0)

        helpers.add_writing_lines(
            evening_cell,
            num_lines=3,
            line_spacing_pt=18,
            numbered=True,
            spacer=False,
            line_width_mm=evening_content_width_mm,
        )

        helpers.add_section_heading(
            evening_cell,
            "Reflections",
            "What challenged me today, and what did I learn?",
        )
        helpers.add_writing_lines(
            evening_cell,
            num_lines=3,
            line_spacing_pt=18,
            numbered=True,
            spacer=False,
            line_width_mm=evening_content_width_mm,
        )

        self.journal.add_page_break()

    def add_weekly_reflection_page(self):
        section = self.add_new_section()
        p_w_title = self.journal.add_paragraph()
        p_w_title.paragraph_format.space_after = Pt(2)
        r_wt = p_w_title.add_run("WEEKLY REFLECTION & ALIGNMENT")
        r_wt.font.name = "Georgia"
        r_wt.font.size = Pt(18)
        r_wt.font.bold = True
        r_wt.font.color.rgb = COLORS.SAGE_DARK

        p_w_sub = self.journal.add_paragraph()
        p_w_sub.paragraph_format.space_after = Pt(10)
        r_ws = p_w_sub.add_run(
            "WEEK OF: [Month DD – Month DD, YYYY]     |     OVERALL PEACE RATING:  1   2   3   4   5   6   7   8   9   10"
        )
        r_ws.font.name = "Calibri"
        r_ws.font.size = Pt(10)
        r_ws.font.bold = True
        r_ws.font.color.rgb = COLORS.MUTED_GRAY

        # Two-column reflection grid
        wk_grid = self.journal.add_table(rows=2, cols=2)
        wk_grid.alignment = table_enum.WD_TABLE_ALIGNMENT.CENTER
        helpers.set_table_borders(wk_grid, color=COLORS.HEX_BORDER, sz="4")

        wk_prompts = [
            (
                "WINS & MOMENTS OF GRATITUDE",
                "What went well this week? Celebrate small acts of presence and progress.",
            ),
            (
                "ENERGY DRAINS & BOUNDARIES",
                "What depleted my energy, and how can I protect my peace next week?",
            ),
            (
                "LESSONS & PATTERNS NOTICED",
                "What did my thoughts, habits, or emotions teach me over the past seven days?",
            ),
            (
                "INTENTION FOR THE WEEK AHEAD",
                "How do I want to feel next week, and what is one supportive habit I will prioritize?",
            ),
        ]

        idx = 0
        for r in range(2):
            row = wk_grid.rows[r]
            row.height = Inches(2.5)
            for c in range(2):
                cell = row.cells[c]
                cell.width = Inches(3.4)
                helpers.set_cell_margins(cell, top=120, bottom=120, left=140, right=140)
                if (r + c) % 2 == 0:
                    helpers.set_cell_background(cell, COLORS.HEX_CREAM)
                title_txt, desc_txt = wk_prompts[idx]
                idx += 1

                p1 = cell.paragraphs[0]
                p1.paragraph_format.space_after = Pt(3)
                r1 = p1.add_run(title_txt)
                r1.font.name = "Calibri"
                r1.font.size = Pt(10)
                r1.font.bold = True
                r1.font.color.rgb = COLORS.SAGE_DARK

                p2 = cell.add_paragraph()
                p2.paragraph_format.space_after = Pt(8)
                r2 = p2.add_run(desc_txt)
                r2.font.size = Pt(9)
                r2.font.italic = True
                r2.font.color.rgb = COLORS.MUTED_GRAY

    def add_notes_page(self):
        section = self.add_new_section()
        helpers.add_section_heading(self.journal, "Notes")
        helpers.add_writing_lines(self.journal, num_lines=25, line_spacing_pt=18)


if __name__ == "__main__":

    # Journal Init and Cover Page
    journal = JournalGenerator()
    cover_img = Path(r"C:\Users\harry\git_projects\skratitude\Skratitude-cover-7.jpg")
    journal.add_hardcover_cover_pages(cover_img)

    # Intro Page
    journal.add_cover_page()

    journal.add_identity_page()

    # TODO HARRY: Add more up-front planning pages at the front?
    # Goal-Setting Page
    # journal.add_goal_setting_page()

    # Weekly Reflection Page
    # journal.add_weekly_reflection_page()

    # Mindfulness Page
    for i in range(0, 240):
        journal.add_mindfulness_page()

    # Open Free-Writing Space
    for i in range(0, 4):
        journal.add_notes_page()

    output_filename = "Mindfulness_Journal_Template.docx"
    journal.journal.save(output_filename)
    print(f"Successfully generated {output_filename}")
