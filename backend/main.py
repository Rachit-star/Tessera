from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

app = FastAPI(title="GridPilot Backend", version="0.1.0")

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


@app.get("/health")
def health():
    return {"status": "ok", "service": "gridpilot-backend"}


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