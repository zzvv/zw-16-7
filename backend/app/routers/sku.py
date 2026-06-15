from fastapi import APIRouter, Depends, HTTPException, UploadFile, File, Form
from fastapi.responses import StreamingResponse
from sqlalchemy.orm import Session
from typing import List, Optional
from io import BytesIO
import uuid
import base64
from openpyxl import Workbook, load_workbook
from decimal import Decimal, InvalidOperation
from app.core.database import get_db
from app.models.models import SKU
from app.schemas.schemas import SKUOut, SKUCreate, SKUUpdate, SKUImportResult, SKUImportError
from app.routers.auth import get_current_user, require_role

router = APIRouter()

_report_cache = {}

_REQUIRED_HEADERS = {
    "编码": "code",
    "名称": "name",
}
_OPTIONAL_HEADERS = {
    "条码": "barcode",
    "分类": "category",
    "规格": "spec",
    "单位": "unit",
    "重量(kg)": "weight_kg",
    "保质期(天)": "shelf_life_days",
    "预警天数": "warning_days",
}
_ALL_HEADERS = {**_REQUIRED_HEADERS, **_OPTIONAL_HEADERS}

@router.get("", response_model=List[SKUOut])
def list_skus(
    skip: int = 0, limit: int = 100,
    category: Optional[str] = None,
    keyword: Optional[str] = None,
    db: Session = Depends(get_db),
    current_user=Depends(get_current_user)
):
    q = db.query(SKU).filter(SKU.is_active == True)
    if category:
        q = q.filter(SKU.category == category)
    if keyword:
        q = q.filter(SKU.name.contains(keyword) | SKU.code.contains(keyword))
    return q.offset(skip).limit(limit).all()

@router.post("", response_model=SKUOut)
def create_sku(data: SKUCreate, db: Session = Depends(get_db), _: SKU = require_role("admin", "warehouse_keeper")):
    if db.query(SKU).filter(SKU.code == data.code).first():
        raise HTTPException(status_code=400, detail="SKU编码已存在")
    if data.barcode and db.query(SKU).filter(SKU.barcode == data.barcode).first():
        raise HTTPException(status_code=400, detail="条码已存在")
    sku = SKU(**data.dict())
    db.add(sku)
    db.commit()
    db.refresh(sku)
    return sku

@router.get("/{sku_id}", response_model=SKUOut)
def get_sku(sku_id: int, db: Session = Depends(get_db), current_user=Depends(get_current_user)):
    sku = db.query(SKU).filter(SKU.id == sku_id, SKU.is_active == True).first()
    if not sku:
        raise HTTPException(status_code=404, detail="SKU不存在")
    return sku

@router.put("/{sku_id}", response_model=SKUOut)
def update_sku(sku_id: int, data: SKUUpdate, db: Session = Depends(get_db), _: SKU = require_role("admin", "warehouse_keeper")):
    sku = db.query(SKU).filter(SKU.id == sku_id).first()
    if not sku:
        raise HTTPException(status_code=404, detail="SKU不存在")
    for field, value in data.dict(exclude_unset=True).items():
        setattr(sku, field, value)
    db.commit()
    db.refresh(sku)
    return sku

@router.delete("/{sku_id}")
def delete_sku(sku_id: int, db: Session = Depends(get_db), _: SKU = require_role("admin")):
    sku = db.query(SKU).filter(SKU.id == sku_id).first()
    if not sku:
        raise HTTPException(status_code=404, detail="SKU不存在")
    sku.is_active = False
    db.commit()
    return {"message": "SKU已禁用"}

@router.get("/categories/list")
def get_categories(db: Session = Depends(get_db)):
    cats = db.query(SKU.category).filter(SKU.is_active == True).distinct().all()
    return [c[0] for c in cats if c[0]]

@router.get("/import/template")
def download_template(_: SKU = Depends(require_role("admin", "warehouse_keeper"))):
    wb = Workbook()
    ws = wb.active
    ws.title = "SKU导入模板"
    headers = list(_ALL_HEADERS.keys())
    ws.append(headers)
    ws.append(["SKU001", "示例商品A", "6901234567890", "电子产品", "100ml*1瓶", "件", "0.5", "365", "30"])
    ws.append(["SKU002", "示例商品B", "", "食品", "500g", "袋", "0.3", "180", "15"])
    for col in range(1, len(headers) + 1):
        ws.cell(row=1, column=col).font = type('obj', (object,), {'bold': True})()
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    headers = {
        "Content-Disposition": "attachment; filename=sku_import_template.xlsx",
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    }
    return StreamingResponse(output, headers=headers, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@router.post("/import", response_model=SKUImportResult)
async def import_skus(
    file: UploadFile = File(...),
    db: Session = Depends(get_db),
    _: SKU = Depends(require_role("admin", "warehouse_keeper"))
):
    if not file.filename or not file.filename.endswith(('.xlsx', '.xls')):
        raise HTTPException(status_code=400, detail="请上传Excel文件(.xlsx或.xls)")
    
    try:
        contents = await file.read()
        wb = load_workbook(filename=BytesIO(contents), data_only=True)
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Excel文件解析失败: {str(e)}")
    
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        raise HTTPException(status_code=400, detail="Excel文件内容为空或格式不正确")
    
    header_row = rows[0]
    header_map = {}
    for idx, cell_val in enumerate(header_row):
        if cell_val is None:
            continue
        val = str(cell_val).strip()
        if val in _ALL_HEADERS:
            header_map[_ALL_HEADERS[val]] = idx
    
    for req_key in _REQUIRED_HEADERS.values():
        if req_key not in header_map:
            raise HTTPException(status_code=400, detail=f"缺少必填列: {[k for k, v in _REQUIRED_HEADERS.items() if v == req_key][0]}")
    
    existing_codes = {s.code for s in db.query(SKU.code).all()}
    existing_barcodes = {s.barcode for s in db.query(SKU.barcode).filter(SKU.barcode != None).all()}
    
    seen_codes = {}
    seen_barcodes = {}
    errors: List[SKUImportError] = []
    valid_data = []
    
    for row_idx in range(1, len(rows)):
        row = rows[row_idx]
        excel_row_num = row_idx + 1
        
        if all(cell is None or (isinstance(cell, str) and not cell.strip()) for cell in row):
            continue
        
        row_errors = []
        data = {
            "code": None,
            "name": None,
            "barcode": None,
            "category": None,
            "spec": None,
            "unit": "件",
            "weight_kg": Decimal("0"),
            "shelf_life_days": 0,
            "warning_days": 7,
        }
        
        for field, col_idx in header_map.items():
            val = row[col_idx] if col_idx < len(row) else None
            if isinstance(val, str):
                val = val.strip()
            data[field] = val
        
        code = data.get("code")
        name = data.get("name")
        
        if not code:
            row_errors.append("编码不能为空")
        elif not isinstance(code, str) and not isinstance(code, (int, float)):
            row_errors.append("编码格式不正确")
        else:
            code_str = str(code)
            data["code"] = code_str
            if code_str in existing_codes:
                row_errors.append(f"编码[{code_str}]在数据库中已存在")
            elif code_str in seen_codes:
                row_errors.append(f"编码[{code_str}]在文件中第{seen_codes[code_str]}行重复")
            else:
                seen_codes[code_str] = excel_row_num
        
        if not name:
            row_errors.append("名称不能为空")
        else:
            data["name"] = str(name)
        
        barcode = data.get("barcode")
        if barcode is not None and barcode != "":
            barcode_str = str(barcode)
            data["barcode"] = barcode_str
            if barcode_str in existing_barcodes:
                row_errors.append(f"条码[{barcode_str}]在数据库中已存在")
            elif barcode_str in seen_barcodes:
                row_errors.append(f"条码[{barcode_str}]在文件中第{seen_barcodes[barcode_str]}行重复")
            else:
                seen_barcodes[barcode_str] = excel_row_num
        else:
            data["barcode"] = None
        
        for opt_field in ["category", "spec"]:
            if data.get(opt_field) is not None:
                data[opt_field] = str(data[opt_field])
        
        if data.get("unit"):
            data["unit"] = str(data["unit"])
        else:
            data["unit"] = "件"
        
        weight_val = data.get("weight_kg")
        if weight_val is not None and weight_val != "":
            try:
                data["weight_kg"] = Decimal(str(weight_val))
                if data["weight_kg"] < 0:
                    row_errors.append("重量不能为负数")
            except (InvalidOperation, ValueError):
                row_errors.append("重量格式不正确，应为数字")
        else:
            data["weight_kg"] = Decimal("0")
        
        for int_field, label in [("shelf_life_days", "保质期"), ("warning_days", "预警天数")]:
            val = data.get(int_field)
            if val is not None and val != "":
                try:
                    int_val = int(float(str(val)))
                    if int_val < 0:
                        row_errors.append(f"{label}不能为负数")
                    data[int_field] = int_val
                except (ValueError, TypeError):
                    row_errors.append(f"{label}格式不正确，应为整数")
        
        if row_errors:
            errors.append(SKUImportError(
                row=excel_row_num,
                errors=row_errors,
                code=str(data["code"]) if data["code"] else None,
                name=str(data["name"]) if data["name"] else None
            ))
        else:
            valid_data.append(data)
    
    success_count = 0
    for item in valid_data:
        try:
            sku = SKU(**item)
            db.add(sku)
            db.commit()
            success_count += 1
        except Exception as e:
            db.rollback()
            errors.append(SKUImportError(
                row=row_idx + 1,
                errors=[f"保存失败: {str(e)}"],
                code=item["code"],
                name=item["name"]
            ))
    
    fail_count = len(errors)
    report_token = None
    
    if errors:
        wb_err = Workbook()
        ws_err = wb_err.active
        ws_err.title = "错误报告"
        err_headers = ["行号", "编码", "名称", "错误原因"]
        ws_err.append(err_headers)
        for err in errors:
            ws_err.append([err.row, err.code or "", err.name or "", "；".join(err.errors)])
        
        output_buf = BytesIO()
        wb_err.save(output_buf)
        output_buf.seek(0)
        report_bytes = output_buf.read()
        report_token = base64.urlsafe_b64encode(uuid.uuid4().bytes).decode('ascii').rstrip('=')
        _report_cache[report_token] = report_bytes
        
        if len(_report_cache) > 100:
            oldest_key = next(iter(_report_cache))
            del _report_cache[oldest_key]
    
    return SKUImportResult(
        success_count=success_count,
        fail_count=fail_count,
        errors=errors,
        report_token=report_token
    )

@router.get("/import/report/{token}")
def download_error_report(token: str, _: SKU = Depends(require_role("admin", "warehouse_keeper"))):
    if token not in _report_cache:
        raise HTTPException(status_code=404, detail="错误报告不存在或已过期")
    report_bytes = _report_cache[token]
    output = BytesIO(report_bytes)
    output.seek(0)
    headers = {
        "Content-Disposition": "attachment; filename=sku_import_errors.xlsx",
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    }
    return StreamingResponse(output, headers=headers, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
