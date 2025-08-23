import json
import logging
import os
import base64
import traceback
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


def set_cell_border(cell, border_color=RGBColor(0, 0, 0), border_width=Pt(1)):
    """
    Add border around a pptx table cell.
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()

    r, g, b = border_color[0], border_color[1], border_color[2]
    hex_color = f"{r:02X}{g:02X}{b:02X}"  # e.g. "000000"

    namespaces = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

    for border_dir in ["lnL", "lnR", "lnT", "lnB"]:  # left, right, top, bottom
        ln = tcPr.find(f"a:{border_dir}", namespaces=namespaces)
        if ln is None:
            ln = OxmlElement(f"a:{border_dir}")  # ✅ add namespace prefix
            tcPr.append(ln)

        # border width (EMU units)
        ln.set("w", str(int(border_width.pt * 12700)))

        # remove existing solidFill if any
        for child in ln.findall("a:solidFill", namespaces=namespaces):
            ln.remove(child)

        # add new solid fill
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", hex_color)
        solidFill.append(srgbClr)
        ln.append(solidFill)

        # line style
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")


class SocketController:
    UPLOAD_DIR = "uploads"
    PROCESSED_DIR = "processed"

    def __init__(self, sio):
        self.sio = sio
        os.makedirs(self.UPLOAD_DIR, exist_ok=True)
        os.makedirs(self.PROCESSED_DIR, exist_ok=True)

        # Register events
        self.sio.on('connect')(self.connect)
        self.sio.on('disconnect')(self.disconnect)
        self.sio.on('upload_excel')(self.upload_excel)

    async def connect(self, sid, environ):
        print(f"Client connected: {sid}")

    async def disconnect(self, sid):
        print(f"Client disconnected: {sid}")

    async def upload_excel(self, sid, data):
        try:
            filename = data.get("filename")
            filedata_b64 = data.get("filedata")

            if not filename or not filedata_b64:
                await self.sio.emit("error", {"message": "Filename or filedata missing"}, room=sid)
                return

            await self.sio.emit("progress", {"message": f"Received file '{filename}'"}, room=sid)

            # Decode and save file
            file_bytes = base64.b64decode(filedata_b64)
            file_path = os.path.join(self.UPLOAD_DIR, filename)
            with open(file_path, "wb") as f:
                f.write(file_bytes)

            # Extract sheets
            excel_file = pd.ExcelFile(file_path, engine="openpyxl")
            sheets = excel_file.sheet_names

            sheet_list_str = "\n 📄".join(f"- {sheet}" for sheet in sheets)
            await self.sio.emit(
                "progress",
                {"message": f"Found {len(sheets)} sheets:\n{sheet_list_str}"},
                room=sid
            )

            # Preview first 5 rows from each sheet
            sheets_preview = {}
            for sheet in sheets:
                df = pd.read_excel(file_path, sheet_name=sheet)
                df = df.where(pd.notnull(df), None)
                df = df.applymap(
                    lambda val: val.isoformat() if isinstance(val, (pd.Timestamp, np.datetime64)) else val
                )
                sheets_preview[sheet] = json.loads(df.head(5).to_json(orient="records", date_format="iso"))

            await self.sio.emit("sheets_preview", {"filename": filename, "sheets": sheets_preview}, room=sid)

            # ✅ Calculate row/column info for each sheet
            for sheet in sheets:
                await self.sio.emit("progress", {"message": "===================================="}, room=sid)
                await self.sio.emit("progress", {"message": f"Processing {sheet} sheet..."}, room=sid)
                await self.calculate_row_column(file_path, sheet, sid=sid)

            await self.sio.emit("progress", {"message": "📑 Generating PowerPoint..."}, room=sid)

            ppt_path = await self.create_ppt(
                sid,
                excel_path=file_path,
                output_filename=f"{os.path.splitext(filename)[0]}.pptx"
            )
            if ppt_path:
                await self.sio.emit("progress", {"message": f"✅ PowerPoint created: {ppt_path}"}, room=sid)
                await self.sio.emit("ppt_ready", {"ppt_path": ppt_path}, room=sid)

        except Exception as e:
            print(f"Error processing file '{filename}': {str(e)}")
            traceback.print_exc()
            await self.sio.emit("error", {"message": str(e)}, room=sid)

    async def calculate_row_column(self, excel_path, sheet_name, sid):
        wb = load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb[sheet_name]

        true_min_row, true_max_row = None, 0
        true_min_col, true_max_col = None, 0

        # --- Scan cells to find data range ---
        for r_idx, row in enumerate(ws.iter_rows(), start=1):
            for c_idx, cell in enumerate(row, start=1):
                if cell.value not in (None, ""):
                    if true_min_row is None or r_idx < true_min_row:
                        true_min_row = r_idx
                    if r_idx > true_max_row:
                        true_max_row = r_idx
                    if true_min_col is None or c_idx < true_min_col:
                        true_min_col = c_idx
                    if c_idx > true_max_col:
                        true_max_col = c_idx

        # --- Find header row (first non-empty row within first 10 rows) ---
        header_row = None
        for row in ws.iter_rows(min_row=1, max_row=10):
            values = [cell.value for cell in row]
            if any(values):
                header_row = values
                break

        if not header_row:
            header_row = []

        # --- Trim header row ---
        first_nonempty_idx = None
        last_nonempty_idx = None
        for idx, val in enumerate(header_row):
            if val not in (None, ""):
                if first_nonempty_idx is None:
                    first_nonempty_idx = idx
                last_nonempty_idx = idx

        if first_nonempty_idx is not None:
            header_row = header_row[first_nonempty_idx:last_nonempty_idx + 1]
            true_column_count = last_nonempty_idx - first_nonempty_idx + 1
        else:
            header_row = []
            true_column_count = 0

        # --- Report ranges ---
        row_range = f"{true_min_row} → {true_max_row}" if true_min_row else "No data"
        col_range = f"{get_column_letter(true_min_col)} → {get_column_letter(true_max_col)}" if true_min_col else "No data"

        logging.info("exact row start and ends at")
        logging.info(f"row range - {row_range}")
        logging.info(f"column range - {col_range}")

        await self.sio.emit("progress", {"message": f"row range - {row_range}"}, room=sid)
        await self.sio.emit("progress", {"message": f"column range - {col_range}"}, room=sid)

        # ✅ Send structured metadata back to frontend
        meta = {
            "rows": true_max_row,
            "columns": true_column_count,
            "range": {
                "rows": row_range,
                "columns": col_range
            },
            "header": header_row
        }

        await self.sio.emit(
            "sheet_meta",
            {"sheet": sheet_name, "meta": meta},
            room=sid
        )

        # Also send progress messages (for logs)
        await self.sio.emit(
            "progress",
            {"message": f"📊 Sheet '{sheet_name}' → Rows: {true_max_row}, Cols: {true_column_count}"},
            room=sid
        )

        return true_max_row, true_column_count, header_row, (true_min_row, true_max_row, true_min_col, true_max_col)

    async def create_ppt(self, sid, excel_path, output_filename="output.pptx"):
        try:
            await self.sio.emit("progress", {"message": "📑 Starting PPT generation..."}, room=sid)

            wb = load_workbook(excel_path, data_only=True)
            prs = Presentation()

            slide_layout = prs.slide_layouts[5]  # blank slide
            left, top, width, height = Inches(0.5), Inches(1), Inches(9), Inches(5.5)

            row_height = Inches(0.3)
            max_rows_per_slide = int(height / row_height)

            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                await self.sio.emit("progress", {"message": f"📄 Processing sheet '{sheet_name}'"}, room=sid)

                # --- Find data range ---
                true_min_row, true_max_row, true_min_col, true_max_col = None, 0, None, 0
                for r_idx, row in enumerate(ws.iter_rows(), start=1):
                    for c_idx, cell in enumerate(row, start=1):
                        if cell.value not in (None, ""):
                            if true_min_row is None or r_idx < true_min_row:
                                true_min_row = r_idx
                            if r_idx > true_max_row:
                                true_max_row = r_idx
                            if true_min_col is None or c_idx < true_min_col:
                                true_min_col = c_idx
                            if c_idx > true_max_col:
                                true_max_col = c_idx

                if not true_min_row:
                    continue

                # --- Extract header ---
                header = [
                    ws.cell(true_min_row, col).value
                    for col in range(true_min_col, true_max_col + 1)
                ]

                # --- Extract data rows ---
                data_rows = []
                for r in range(true_min_row + 1, true_max_row + 1):
                    row_data = [
                        ws.cell(r, c).value if ws.cell(r, c).value is not None else ""
                        for c in range(true_min_col, true_max_col + 1)
                    ]
                    data_rows.append(row_data)

                # --- Chunk data ---
                chunk_size = max_rows_per_slide - 1
                for i in range(0, len(data_rows), chunk_size):
                    chunk = data_rows[i:i + chunk_size]
                    slide = prs.slides.add_slide(slide_layout)

                    # Title
                    title_shape = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(8), Inches(0.5))
                    title_tf = title_shape.text_frame
                    title_tf.text = f"Sheet: {sheet_name}"
                    title_tf.paragraphs[0].font.size = Pt(18)
                    title_tf.paragraphs[0].alignment = PP_ALIGN.CENTER

                    # Table
                    rows = 1 + len(chunk)
                    cols = len(header)
                    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

                    # --- Header row ---
                    for col_idx, h in enumerate(header):
                        cell = table.cell(0, col_idx)
                        cell.text = str(h) if h is not None else ""
                        para = cell.text_frame.paragraphs[0]
                        para.font.bold = True
                        para.font.size = Pt(12)  # consistent font
                        para.font.color.rgb = RGBColor(255, 255, 255)
                        para.alignment = PP_ALIGN.CENTER

                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(0, 102, 204)

                        # Add border
                        set_cell_border(cell)

                    # --- Data rows ---
                    for r_idx, row_data in enumerate(chunk, start=1):
                        for c_idx, val in enumerate(row_data):
                            cell = table.cell(r_idx, c_idx)
                            cell.text = str(val) if val is not None else ""
                            para = cell.text_frame.paragraphs[0]
                            para.font.size = Pt(12)  # consistent font
                            para.alignment = PP_ALIGN.LEFT
                            cell.fill.solid()
                            cell.fill.fore_color.rgb = RGBColor(255, 255, 255)
                            set_cell_border(cell)

            ppt_path = os.path.join(self.PROCESSED_DIR, output_filename)
            prs.save(ppt_path)

            await self.sio.emit("progress", {"message": f"✅ PPT generated: {ppt_path}"}, room=sid)
            await self.sio.emit("ppt_ready", {"file": ppt_path}, room=sid)
            return ppt_path

        except Exception as e:
            print(f"Error in create_ppt: {str(e)}")
            traceback.print_exc()
            await self.sio.emit("error", {"message": f"PPT generation failed: {str(e)}"}, room=sid)
            return None
