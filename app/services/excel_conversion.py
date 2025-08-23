import pandas as pd
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Inches


class ExcelConversion:
    def __init__(self):
        self.prs = Presentation()
        self.slide_width = self.prs.slide_width
        self.slide_height = self.prs.slide_height
        self.max_rows_per_slide = 20  # Adjust based on how many rows fit nicely

    def add_sheet_to_presentation(self, sheet_name: str, df: pd.DataFrame):
        # Split dataframe into chunks of max_rows_per_slide
        chunks = [df[i:i+self.max_rows_per_slide] for i in range(0, len(df), self.max_rows_per_slide)]

        for i, chunk in enumerate(chunks):
            slide = self.prs.slides.add_slide(self.prs.slide_layouts[5])  # Blank slide

            # Add title textbox with sheet name and page number if multiple slides
            title_text = sheet_name
            if len(chunks) > 1:
                title_text += f" (Part {i+1} of {len(chunks)})"
            self._add_title(slide, title_text)

            # Add the table
            self._add_table(slide, chunk)

    def _add_title(self, slide, text):
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.5))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = text
        font = run.font
        font.size = Pt(24)
        font.bold = True
        p.alignment = PP_ALIGN.CENTER

    def _add_table(self, slide, df: pd.DataFrame):
        rows, cols = df.shape
        rows += 1  # for header row

        # Calculate column widths evenly (or customize)
        table_width = Inches(9)
        table_height = Inches(5)
        col_width = table_width / cols
        row_height = table_height / rows

        left = Inches(0.5)
        top = Inches(1)

        table_shape = slide.shapes.add_table(rows, cols, left, top, table_width, table_height)
        table = table_shape.table

        # Set header row
        for col_idx, col_name in enumerate(df.columns):
            cell = table.cell(0, col_idx)
            cell.text = str(col_name)
            self._format_cell(cell, header=True)

        # Fill data rows
        for row_idx in range(rows-1):
            for col_idx in range(cols):
                cell = table.cell(row_idx+1, col_idx)
                value = df.iat[row_idx, col_idx]
                cell.text = "" if pd.isna(value) else str(value)
                self._format_cell(cell)

    def _format_cell(self, cell, header=False):
        cell.text_frame.paragraphs[0].font.size = Pt(10 if not header else 12)
        cell.text_frame.paragraphs[0].font.bold = header
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        # Optional: set font color or fill color for header
        if header:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0x4F, 0x81, 0xBD)  # Blue header background
            cell.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)  # White font

    def save(self, filepath):
        self.prs.save(filepath)
