import os
import shutil
import pandas as pd
from fastapi import UploadFile, HTTPException

from app.services.excel_conversion import ExcelConversion


class UploadService:
    UPLOAD_DIR = "uploads"
    PROCESSED_DIR = "processed"

    @staticmethod
    def validate_file_type(file: UploadFile):
        if not file.filename.endswith((".xlsx", ".xls")):
            raise HTTPException(
                status_code=400,
                detail="Invalid file type. Only .xlsx and .xls allowed."
            )

    @staticmethod
    def save_file_to_disk(file: UploadFile) -> str:
        os.makedirs(UploadService.UPLOAD_DIR, exist_ok=True)
        file_path = os.path.join(UploadService.UPLOAD_DIR, file.filename)

        with open(file_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)

        return file_path

    @staticmethod
    def extract_sheet_names(file_path: str):
        try:
            excel_file = pd.ExcelFile(file_path, engine="openpyxl")
            return excel_file.sheet_names
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to read Excel file: {str(e)}")

    @classmethod
    def process_excel_upload(cls, file: UploadFile):
        cls.validate_file_type(file)
        file_path = cls.save_file_to_disk(file)
        sheet_names = cls.extract_sheet_names(file_path)
        return file_path, file.filename, sheet_names

    @classmethod
    def background_process_excel(cls, file_path: str, filename: str):
        try:
            excel_file = pd.ExcelFile(file_path, engine="openpyxl")

            # Create the processed directory if not exists
            os.makedirs(cls.PROCESSED_DIR, exist_ok=True)

            # Prepare a new PPT presentation object
            ppt = ExcelConversion()

            # Iterate over each sheet, convert to slides
            for sheet in excel_file.sheet_names:
                df = pd.read_excel(excel_file, sheet_name=sheet)
                ppt.add_sheet_to_presentation(sheet, df)

            # Save the ppt file to processed folder
            processed_ppt_path = os.path.join(cls.PROCESSED_DIR, f"{os.path.splitext(filename)[0]}.pptx")
            ppt.save(processed_ppt_path)

            print(f"\nBackground processing complete. PPT saved at: {processed_ppt_path}")

        except Exception as e:
            print(f"Background processing failed: {str(e)}")