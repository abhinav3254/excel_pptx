from fastapi import APIRouter, UploadFile, File, BackgroundTasks
from app.services.upload_service import UploadService

router = APIRouter()

@router.post("/upload-excel")
async def upload_excel(file: UploadFile = File(...), background_tasks: BackgroundTasks = None):
    file_path, filename, sheets = UploadService.process_excel_upload(file)

    # Schedule background task to process the excel data and save processed file
    background_tasks.add_task(UploadService.background_process_excel, file_path, filename)

    return {
        "filename": filename,
        "message": "File uploaded successfully. We will let you know once the background processing is done.",
        "sheets": sheets
    }
