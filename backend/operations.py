from typing import Annotated, Literal, Union
from pydantic import BaseModel, Field


class CreateSheetParams(BaseModel):
    name: str = Field(min_length=1, max_length=31)


class SortRangeParams(BaseModel):
    sheet: str = Field(min_length=1)
    column: str = Field(min_length=1)
    ascending: bool = True


class FilterRowsParams(BaseModel):
    sheet: str = Field(min_length=1)
    column: str = Field(min_length=1)
    operator: Literal["equals", "not_equals", "contains", "greater_than", "less_than"]
    value: Union[str, int, float]
    target_sheet: str = Field(min_length=1, max_length=31)


class RemoveDuplicatesParams(BaseModel):
    sheet: str = Field(min_length=1)
    columns: list[str] | None = None


class AddFormulaColumnParams(BaseModel):
    sheet: str = Field(min_length=1)
    new_column: str = Field(min_length=1)
    formula_template: str = Field(min_length=2)  # e.g. "=B{row}+C{row}"


class GroupSummaryParams(BaseModel):
    sheet: str = Field(min_length=1)
    group_by: str = Field(min_length=1)
    value_column: str = Field(min_length=1)
    agg: Literal["sum", "average", "count", "min", "max"]
    target_sheet: str = Field(min_length=1, max_length=31)


class CreateSheetOp(BaseModel):
    operation: Literal["create_sheet"]
    parameters: CreateSheetParams


class SortRangeOp(BaseModel):
    operation: Literal["sort_range"]
    parameters: SortRangeParams


class FilterRowsOp(BaseModel):
    operation: Literal["filter_rows"]
    parameters: FilterRowsParams


class RemoveDuplicatesOp(BaseModel):
    operation: Literal["remove_duplicates"]
    parameters: RemoveDuplicatesParams


class AddFormulaColumnOp(BaseModel):
    operation: Literal["add_formula_column"]
    parameters: AddFormulaColumnParams


class GroupSummaryOp(BaseModel):
    operation: Literal["group_summary"]
    parameters: GroupSummaryParams


OperationItem = Annotated[
    Union[
        CreateSheetOp,
        SortRangeOp,
        FilterRowsOp,
        RemoveDuplicatesOp,
        AddFormulaColumnOp,
        GroupSummaryOp,
    ],
    Field(discriminator="operation"),
]


class PlanValidationRequest(BaseModel):
    operations: list[OperationItem] = Field(min_length=1)
    workbook_profile: dict | None = None


def validate_operations_plan(operations: list[OperationItem], workbook_profile: dict | None):
    errors = []

    known_sheets = {}
    if workbook_profile and "sheets" in workbook_profile:
        for s in workbook_profile["sheets"]:
            known_sheets[s["name"]] = set(s.get("headers", []))

    created_sheets = set()

    for idx, op in enumerate(operations):
        step = idx + 1
        p = op.parameters

        if op.operation == "create_sheet":
            if p.name in known_sheets or p.name in created_sheets:
                errors.append(f"Step {step}: Sheet '{p.name}' already exists.")
            else:
                created_sheets.add(p.name)
            continue

        # Validate target sheet exists (unless workbook_profile wasn't provided)
        if known_sheets and p.sheet not in known_sheets and p.sheet not in created_sheets:
            errors.append(f"Step {step}: Sheet '{p.sheet}' does not exist.")
            continue

        cols = known_sheets.get(p.sheet, set())

        if op.operation == "sort_range":
            if cols and p.column not in cols:
                errors.append(f"Step {step}: Column '{p.column}' not found in '{p.sheet}'.")

        elif op.operation == "filter_rows":
            if cols and p.column not in cols:
                errors.append(f"Step {step}: Column '{p.column}' not found in '{p.sheet}'.")
            created_sheets.add(p.target_sheet)

        elif op.operation == "remove_duplicates":
            if cols and p.columns:
                missing = [c for c in p.columns if c not in cols]
                if missing:
                    errors.append(f"Step {step}: Columns {missing} not found in '{p.sheet}'.")

        elif op.operation == "add_formula_column":
            if not p.formula_template.startswith("="):
                errors.append(f"Step {step}: formula_template must start with '='.")
            if cols and p.new_column in cols:
                errors.append(f"Step {step}: Column '{p.new_column}' already exists in '{p.sheet}'.")
            elif p.sheet in known_sheets:
                known_sheets[p.sheet].add(p.new_column)

        elif op.operation == "group_summary":
            if cols:
                if p.group_by not in cols:
                    errors.append(f"Step {step}: group_by '{p.group_by}' not found in '{p.sheet}'.")
                if p.value_column not in cols:
                    errors.append(f"Step {step}: value_column '{p.value_column}' not found in '{p.sheet}'.")
            created_sheets.add(p.target_sheet)
            known_sheets[p.target_sheet] = {p.group_by, f"{p.agg}_{p.value_column}"}

    return {
        "valid": len(errors) == 0,
        "step_count": len(operations),
        "errors": errors,
        "operations": [op.model_dump() for op in operations],
    }