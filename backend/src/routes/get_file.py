from fastapi import APIRouter, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse

from io import BytesIO
from pathlib import Path
from urllib.parse import quote
import logging

from ..controller.formatter import process_manuscript

router = APIRouter()
logger = logging.getLogger(__name__)

DOCX_MEDIA_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "wordprocessingml.document"
)


@router.post(
    "/api/upload",
    summary="Format and download a manuscript",
    description=(
        "Upload a Microsoft Word (.docx) manuscript. "
        "The API applies JSST formatting to the elements "
        "it identifies and returns a formatted Word file."
    ),
    response_class=StreamingResponse,
    responses={
        200: {
            "description": "Formatted manuscript ready for download.",
            "content": {
                DOCX_MEDIA_TYPE: {
                    "schema": {
                        "type": "string",
                        "format": "binary"
                    }
                }
            }
        },
        400: {
            "description": "Unsupported file extension.",
            "content": {
                "application/json": {
                    "example": {
                        "detail": "Only .docx files are allowed"
                    }
                }
            }
        },
        422: {
            "description": "Required manuscript file is missing.",
            "content": {
                "application/json": {
                    "example": {
                        "detail": [
                            {
                                "loc": ["body", "file"],
                                "msg": "Field required",
                                "type": "missing"
                            }
                        ]
                    }
                }
            }
        },
        500: {
            "description": "Manuscript formatting failed.",
            "content": {
                "application/json": {
                    "example": {
                        "detail": "Manuscript formatting failed."
                    }
                }
            }
        }
    }
)
async def upload_manuscript(file: UploadFile = File(...)):

    try:
        if not file.filename or not file.filename.lower().endswith(".docx"):
            raise HTTPException(
                status_code=400,
                detail="Only .docx files are allowed"
            )

        content = await file.read()

        # Call the imported formatter function
        output_file, output_name = process_manuscript(
            content,
            file.filename
        )

        return StreamingResponse(
            output_file,
            media_type=DOCX_MEDIA_TYPE,
            headers={
                "Content-Disposition":
                    f"attachment; filename*=UTF-8''{quote(output_name, safe='')}"
            }
        )

    except HTTPException:
        raise

    except Exception:
        logger.exception("Manuscript formatting failed")
        raise HTTPException(
            status_code=500,
            detail="Manuscript formatting failed."
        )

    finally:
        await file.close()