from __future__ import annotations

import os
import threading
from datetime import datetime, date
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel, Field
from openpyxl import load_workbook

APP_DIR = Path(__file__).resolve().parent

# Path to your Excel file (template + live data)
from pathlib import Path
import os, shutil

APP_DIR = Path(__file__).resolve().parent

DATA_DIR = Path(os.getenv("DATA_DIR", str(APP_DIR)))
DATA_DIR.mkdir(parents=True, exist_ok=True)

EXCEL_PATH = DATA_DIR / "Nhat_ky_ban_hang_Vit_quay.xlsx"
TEMPLATE_PATH = APP_DIR / "Nhat_ky_ban_hang_Vit_quay.xlsx"

# Nếu file trên disk chưa có (lần deploy đầu), copy từ template kèm trong repo
if not EXCEL_PATH.exists():
    shutil.copyfile(TEMPLATE_PATH, EXCEL_PATH)


# Basic write lock (avoids corrupted file on simultaneous submits)
_write_lock = threading.Lock()

app = FastAPI(title="Vit Quay Sales Logger")

class OrderIn(BaseModel):
    ngay: date = Field(..., description="Ngày bán (YYYY-MM-DD)")
    kenh: Optional[str] = Field(None, description="Tại quầy/Zalo/Facebook/Ship/Khác")
    san_pham: str = Field(..., description="Tên sản phẩm")
    so_luong: float = Field(..., gt=0, description="Số lượng")
    don_gia: int = Field(..., ge=0, description="Đơn giá (VND)")
    giam_gia: int = Field(0, ge=0, description="Giảm giá (VND)")
    thanh_toan: str = Field("Tien mat", description="Tien mat/Chuyen khoan")
    ghi_chu: Optional[str] = None

def _find_next_row(ws, col_letter="A", start_row=2, max_row=5000) -> int:
    """Find next empty row by scanning a key column (A=Ngay)."""
    for r in range(start_row, max_row + 1):
        if ws[f"{col_letter}{r}"].value in (None, ""):
            return r
    raise RuntimeError("Sheet đầy, tăng max_row.")

def _next_order_id(ws, ngay: date) -> str:
    """Generate Ma_don as yyyymmdd-XXX within the same date."""
    prefix = ngay.strftime("%Y%m%d")
    max_seq = 0
    # scan Ma_don column (B)
    for r in range(2, ws.max_row + 1):
        v = ws[f"B{r}"].value
        if isinstance(v, str) and v.startswith(prefix + "-"):
            try:
                seq = int(v.split("-")[-1])
                max_seq = max(max_seq, seq)
            except:
                pass
    return f"{prefix}-{max_seq+1:03d}"

@app.get("/", response_class=HTMLResponse)
def home():
    html_path = APP_DIR / "index.html"
    return html_path.read_text(encoding="utf-8")

@app.post("/api/order")
def add_order(order: OrderIn):
    if not EXCEL_PATH.exists():
        raise HTTPException(status_code=500, detail="Không tìm thấy file Excel.")

    with _write_lock:
        wb = load_workbook(EXCEL_PATH)
        if "DON_HANG" not in wb.sheetnames:
            raise HTTPException(status_code=500, detail="Thiếu sheet DON_HANG trong Excel.")
        ws = wb["DON_HANG"]

        row = _find_next_row(ws, "A", 2, 5000)
        ma_don = _next_order_id(ws, order.ngay)

        # Columns:
        # A Ngay | B Ma_don | C Kenh | D San_pham | E So_luong | F Don_gia
        # G Giam_gia | H Thanh_tien | I Thanh_toan | J Ghi_chu | K Tuan | L Nam
        ws[f"A{row}"].value = order.ngay
        ws[f"B{row}"].value = ma_don
        ws[f"C{row}"].value = order.kenh or ""
        ws[f"D{row}"].value = order.san_pham
        ws[f"E{row}"].value = order.so_luong
        ws[f"F{row}"].value = order.don_gia
        ws[f"G{row}"].value = order.giam_gia
        ws[f"I{row}"].value = order.thanh_toan
        ws[f"J{row}"].value = order.ghi_chu or ""

        # Keep formulas consistent with template (H/K/L)
        ws[f"H{row}"].value = f'=IF(OR(E{row}="",F{row}=""),"",E{row}*F{row}-IF(G{row}="",0,G{row}))'
        ws[f"K{row}"].value = f'=IF(A{row}="","",WEEKNUM(A{row},2))'
        ws[f"L{row}"].value = f'=IF(A{row}="","",YEAR(A{row}))'

        # Basic number formats (optional, but helps when opening in Excel)
        ws[f"A{row}"].number_format = "yyyy-mm-dd"
        ws[f"F{row}"].number_format = '#,##0'
        ws[f"G{row}"].number_format = '#,##0'
        ws[f"H{row}"].number_format = '#,##0'

        wb.save(EXCEL_PATH)

    return {"ok": True, "ma_don": ma_don}

@app.get("/download")
def download_excel():
    if not EXCEL_PATH.exists():
        raise HTTPException(status_code=500, detail="Không tìm thấy file Excel.")
    # Download the current Excel (updated)
    return FileResponse(
        path=str(EXCEL_PATH),
        filename="Nhat_ky_ban_hang_Vit_quay.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
