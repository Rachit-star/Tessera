from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from profiler import profile_workbook
from operations import PlanValidationRequest, validate_operations_plan

app = FastAPI(title="Tessera Backend", version="0.3.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["https://localhost:3000"],
    allow_methods=["*"],
    allow_headers=["*"],
)


class SelectionPayload(BaseModel):
    workbook_name: str
    active_sheet: str
    sheet_names: list[str]
    address: str
    values: list[list[object]]


class SheetSnapshot(BaseModel):
    name: str
    is_empty: bool
    address: str | None = None
    total_rows: int = 0
    total_columns: int = 0
    tables: list[str] = []
    values: list[list[object]] = []
    formulas: list[list[object]] = []


class WorkbookSnapshotPayload(BaseModel):
    workbook_name: str
    sheets: list[SheetSnapshot]


@app.get("/health")
def health():
    return {"status": "ok", "service": "tessera-backend"}


@app.post("/workbook/inspect-selection")
def inspect_selection(payload: SelectionPayload):
    rows = len(payload.values)
    cols = len(payload.values[0]) if rows > 0 else 0
    non_empty = sum(
        1
        for row in payload.values
        for cell in row
        if cell is not None and str(cell).strip() != ""
    )
    return {
        "received": True,
        "workbook": payload.workbook_name,
        "active_sheet": payload.active_sheet,
        "total_sheets": len(payload.sheet_names),
        "address": payload.address,
        "rows": rows,
        "columns": cols,
        "non_empty_cells": non_empty,
    }


@app.post("/workbook/profile")
def workbook_profile(payload: WorkbookSnapshotPayload):
    return profile_workbook(payload.workbook_name, payload.sheets)


@app.post("/operations/validate")
def validate_plan(payload: PlanValidationRequest):
    return validate_operations_plan(payload.operations, payload.workbook_profile)