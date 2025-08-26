import io
import json
import logging
import os
import base64
import traceback
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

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
                # Date-only conversion for preview
                df = df.applymap(
                    lambda val: val.date().isoformat() if isinstance(val, (pd.Timestamp, np.datetime64)) else val
                )
                sheets_preview[sheet] = json.loads(df.head(5).to_json(orient="records", date_format="iso"))

            await self.sio.emit("sheets_preview", {"filename": filename, "sheets": sheets_preview}, room=sid)

            # ✅ Calculate row/column info for each sheet
            for sheet in sheets:
                await self.sio.emit("progress", {"message": "===================================="}, room=sid)
                await self.sio.emit("progress", {"message": f"Processing {sheet} sheet..."}, room=sid)
                await self.calculate_row_column(file_path, sheet, sid=sid)

            await self.sio.emit("progress", {"message": "📑 Generating PowerPoint..."}, room=sid)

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

        # --- Find header row ---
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

        # --- Extract actual data range into DataFrame ---
        df = pd.read_excel(excel_path, sheet_name=sheet_name, engine="openpyxl",
                           header=None, skiprows=true_min_row - 1,
                           nrows=true_max_row - true_min_row + 1,
                           usecols=range(true_min_col - 1, true_max_col))
        df = df.where(pd.notnull(df), "")

        # --- Convert datetime → date only ---
        df = df.applymap(lambda val: val.date().isoformat() if isinstance(val, (pd.Timestamp, np.datetime64)) else val)

        # --- Fill merged/empty cells downwards to handle multi-row merges ---
        # for c in df.columns:
        #     df[c] = df[c].replace("", np.nan).ffill()

        # --- Convert to CSV string ---
        csv_buffer = io.StringIO()
        df.to_csv(csv_buffer, index=False, header=False)
        csv_data = csv_buffer.getvalue()

        # --- Send CSV to UI ---
        await self.sio.emit("sheet_csv", {"sheet": sheet_name, "csv": csv_data}, room=sid)

        # --- Send metadata ---
        row_range = f"{true_min_row} → {true_max_row}" if true_min_row else "No data"
        col_range = f"{get_column_letter(true_min_col)} → {get_column_letter(true_max_col)}" if true_min_col else "No data"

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

        await self.sio.emit(
            "progress",
            {"message": f"📊 Sheet '{sheet_name}' → Rows: {true_max_row}, Cols: {true_column_count}"},
            room=sid
        )

        return true_max_row, true_column_count, header_row, (true_min_row, true_max_row, true_min_col, true_max_col)
