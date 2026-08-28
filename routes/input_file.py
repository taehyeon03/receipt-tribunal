"""거래내역서 파일 변환 API."""
from pathlib import Path
from urllib.parse import quote

from fastapi import APIRouter, Query, Request
from fastapi.responses import JSONResponse, Response

from services.transaction_file_service import MAX_FILE_SIZE, TransactionFileError, convert_to_csv

router = APIRouter(prefix="/api/input-file", tags=["input-file"])


@router.post("")
async def convert_input_file(request: Request, filename: str = Query(..., min_length=1, max_length=255)):
    """요청 본문의 PDF/Excel을 CSV 다운로드로 반환한다(서버에는 원본을 보관하지 않음)."""
    try:
        content = bytearray()
        async for chunk in request.stream():
            content.extend(chunk)
            if len(content) > MAX_FILE_SIZE:
                raise TransactionFileError("파일은 최대 10MB까지 업로드할 수 있습니다.")
        csv_bytes, row_count = convert_to_csv(filename, bytes(content))
    except TransactionFileError as exc:
        return JSONResponse(
            status_code=400,
            content={"success": False, "error": {"code": "FILE_CONVERSION_ERROR", "message": str(exc)}},
        )

    output_name = f"{Path(filename).stem}_변환.csv"
    return Response(
        content=csv_bytes,
        media_type="text/csv; charset=utf-8",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(output_name)}",
            "X-Transaction-Count": str(row_count),
        },
    )
