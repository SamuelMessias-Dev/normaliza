from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field


class Stage(StrEnum):
    UPLOADED = "uploaded"
    QUEUED = "queued"
    VALIDATING = "validating"
    CLASSIFYING = "classifying"
    FORMATTING = "formatting"
    VERIFYING = "verifying"
    EXPORTING = "exporting"
    COMPLETED = "completed"
    FAILED = "failed"


class Options(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)

    font: str = "Times New Roman"
    institution: str = Field("", max_length=160)
    course: str = Field("", max_length=160)
    authors: str = Field("", max_length=240)
    title: str = Field("", max_length=240)
    subtitle: str = Field("", max_length=200)
    discipline: str = Field("", max_length=160)
    professor: str = Field("", max_length=160)
    city: str = Field("", max_length=120)
    year: str = Field("", pattern=r"^([0-9]{4})?$")
    nature: str = Field("", max_length=400)
    cover: bool = False
    title_page: bool = False
    toc: bool = False
    keep_existing: bool = True
    layout: Literal["compacto", "completo"] = "compacto"



class Status(BaseModel):
    id: str
    status: Stage
    message: str | None = None
    metadata: dict[str, str] | None = None


class Report(Status):
    profile: str
    version: str
    changes: list[str] = Field(default_factory=list)
    elements: dict[str, int] = Field(default_factory=dict)
    classifications: list[dict] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    pending: list[str] = Field(default_factory=list)
    limitations: list[str] = Field(default_factory=list)
    integrity: dict[str, int | bool] | None = None
    pages: int | None = None
    pagination: dict | None = None
    elapsed_seconds: float = 0
