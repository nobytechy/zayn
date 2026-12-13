"""The contract between the Excel add-in, this backend and the AI.

The add-in sends a SheetProfile: column names, what they mean, the category values (so
"Avondale" can be recognised) and a few sample rows. Never the whole sheet.

The AI answers with a BrainAnswer: either a Plan (what to calculate) or a short Reply (for
questions that aren't calculations, or when the sheet lacks what's needed, e.g. profit
without a cost column). The add-in computes every number itself.
"""
from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, ConfigDict, Field


class Column(BaseModel):
    name: str = Field(max_length=200)
    kind: str = Field(max_length=30)                        # money, category, phone, date, ...
    values: list[str] = Field(default_factory=list, max_length=60)   # category values only


class SheetProfile(BaseModel):
    name: str = Field(max_length=200)
    rows: int = Field(ge=0)
    columns: list[Column] = Field(max_length=200)
    sample_rows: list[list[str]] = Field(default_factory=list, max_length=8)


class Turn(BaseModel):
    role: Literal["user", "zayn"]
    text: str = Field(max_length=4000)


class BrainRequest(BaseModel):
    question: str = Field(min_length=1, max_length=1000)
    sheet: SheetProfile
    history: list[Turn] = Field(default_factory=list, max_length=12)
    last_plan: dict | None = None


class FilterSpec(BaseModel):
    model_config = ConfigDict(extra="ignore")
    column: str
    values: list[str] = Field(min_length=1, max_length=20)


class DifferenceSpec(BaseModel):
    """A measure computed per row as plus - minus, e.g. Profit = Sales - Cost."""
    model_config = ConfigDict(extra="ignore")
    name: str = Field(max_length=60)
    plus: str
    minus: str


class Plan(BaseModel):
    model_config = ConfigDict(extra="ignore")
    aggregate: Literal["sum", "average", "count", "max", "min"] = "sum"
    measures: list[str] = Field(default_factory=list, max_length=6)
    difference: DifferenceSpec | None = None
    group_by: str | None = None
    filters: list[FilterSpec] = Field(default_factory=list, max_length=6)
    top: int | None = Field(default=None, ge=1, le=100)
    ascending: bool = False

    def columns_used(self) -> set[str]:
        used = set(self.measures) | {f.column for f in self.filters}
        if self.group_by:
            used.add(self.group_by)
        if self.difference:
            used |= {self.difference.plus, self.difference.minus}
        return used


class BrainAnswer(BaseModel):
    model_config = ConfigDict(extra="ignore")
    type: Literal["plan", "reply", "command"]   # command: one of Zayn's own skills, run in Excel
    intro: str = Field(default="", max_length=300)          # one sentence before the numbers
    text: str = Field(default="", max_length=1500)          # the reply, or the command phrase
    plan: Plan | None = None
