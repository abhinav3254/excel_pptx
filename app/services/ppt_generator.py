import logging
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


# Configure logging
logging.basicConfig(
    level=logging.DEBUG,  # change to INFO if too verbose
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler()]
)


class PPTGenerator:

    def hex_to_rgb(self, color):
        """Convert openpyxl Color or hex string to (R, G, B) tuple for pptx RGBColor."""
        default_rgb = (255, 255, 255)

        if color is None:
            logging.debug("No color provided, using default white")
            return default_rgb

        if isinstance(color, RGBColor):
            logging.debug(f"Already RGBColor: {color}")
            return (color.rgb[0], color.rgb[1], color.rgb[2])

        if hasattr(color, "rgb") and color.rgb:
            hex_color = color.rgb
        else:
            hex_color = str(color)

        if isinstance(hex_color, str) and len(hex_color) == 8:
            hex_color = hex_color[2:]

        if not isinstance(hex_color, str) or len(hex_color) != 6:
            logging.warning(f"Invalid hex color {hex_color}, using default")
            return default_rgb

        try:
            rgb_tuple = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
            logging.debug(f"Converted {hex_color} to {rgb_tuple}")
            return rgb_tuple
        except ValueError:
            logging.error(f"Failed to convert {hex_color}, using default")
            return default_rgb

    def create_ppt_from_excel_sheet(self, excel_path, sheet_name, output_path):
        logging.info(f"Loading workbook: {excel_path}")
        wb = load_workbook(excel_path)
        ws = wb[sheet_name]
        logging.info(f"Loaded sheet: {sheet_name}")

        prs = Presentation()
        slide_layout = prs.slide_layouts[5]  # blank layout

        left, top, width, height = Inches(0.5), Inches(0.5), Inches(9), Inches(5)
        max_rows_per_slide = 20

        max_row, max_col = ws.max_row, ws.max_column

        # Detect actual used columns
        def last_used_col(ws):
            for col in reversed(range(1, max_col + 1)):
                for row in range(1, max_row + 1):
                    if ws.cell(row, col).value not in (None, ""):
                        return col
            return 1

        actual_cols = last_used_col(ws)
        logging.info(f"Detected actual columns: {actual_cols}, rows: {max_row}")

        start_row, data_start_row = 1, 2
        data_rows = max_row - 1
        slides_needed = (data_rows // max_rows_per_slide) + (1 if data_rows % max_rows_per_slide else 0)
        logging.info(f"Total slides needed: {slides_needed}")

        for slide_idx in range(slides_needed):
            logging.info(f"Creating slide {slide_idx + 1}/{slides_needed}")
            slide = prs.slides.add_slide(slide_layout)

            chunk_start = data_start_row + slide_idx * max_rows_per_slide
            chunk_end = min(chunk_start + max_rows_per_slide - 1, max_row)
            rows_in_slide = (chunk_end - chunk_start + 1) + 1  # header row
            logging.debug(f"Slide {slide_idx+1}: rows {chunk_start} to {chunk_end}, total {rows_in_slide}")

            table = slide.shapes.add_table(rows_in_slide, actual_cols, left, top, width, height).table

            # --- Header ---
            for col_idx, cell in enumerate(header_row):
                cell_text = str(cell.value) if cell.value is not None else ""
                ppt_cell = table.cell(0, col_idx)

                # Clear default paragraph text
                ppt_cell.text = ""
                p = ppt_cell.text_frame.paragraphs[0]
                run = p.add_run()
                run.text = cell_text

                if cell.font and cell.font.bold:
                    run.font.bold = True
                if cell.font and cell.font.size:
                    run.font.size = Pt(cell.font.size)

                if cell.alignment and cell.alignment.horizontal:
                    if cell.alignment.horizontal == "center":
                        p.alignment = PP_ALIGN.CENTER
                    elif cell.alignment.horizontal == "right":
                        p.alignment = PP_ALIGN.RIGHT

                if cell.fill and cell.fill.fill_type == "solid" and cell.fill.start_color:
                    rgb = self.hex_to_rgb(cell.fill.start_color)
                    ppt_cell.fill.solid()
                    ppt_cell.fill.fore_color.rgb = RGBColor(*rgb)

            # --- Data Rows ---
            for ppt_row_idx, excel_row_idx in enumerate(range(chunk_start, chunk_end + 1), start=1):
                excel_row = list(ws.iter_rows(min_row=excel_row_idx, max_row=excel_row_idx,
                                              max_col=actual_cols, values_only=False))[0]
                for col_idx, cell in enumerate(excel_row):
                    cell_text = str(cell.value) if cell.value is not None else ""
                    ppt_cell = table.cell(ppt_row_idx, col_idx)

                    # Clear default paragraph text
                    ppt_cell.text = ""
                    p = ppt_cell.text_frame.paragraphs[0]
                    run = p.add_run()
                    run.text = cell_text

                    if cell.font and cell.font.bold:
                        run.font.bold = True
                    if cell.font and cell.font.size:
                        run.font.size = Pt(cell.font.size)

                    if cell.alignment and cell.alignment.horizontal:
                        if cell.alignment.horizontal == "center":
                            p.alignment = PP_ALIGN.CENTER
                        elif cell.alignment.horizontal == "right":
                            p.alignment = PP_ALIGN.RIGHT

        prs.save(output_path)
        logging.info(f"Presentation saved: {output_path}")
