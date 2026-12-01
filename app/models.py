"""Pydantic v2 data models for CO-PO-PSO blueprint configuration."""

from typing import Literal
from pydantic import BaseModel, Field, field_validator, model_validator

from app.config import (
    MAX_CO_COUNT,
    MAX_LAB_EXPERIMENTS,
    MAX_MIDSEM_QUESTIONS,
    MAX_STUDENTS,
    MAX_TOPICS,
    MIN_CO_COUNT,
)


class SubjectInfo(BaseModel):
    """Academic metadata for the subject."""

    instructor_name: str = Field(default="", max_length=120)
    subject_name: str = Field(..., min_length=1, max_length=160)
    subject_code: str = Field(..., min_length=1, max_length=40)
    academic_term: str = Field(default="ODD", min_length=1, max_length=40)
    academic_year: str = Field(default="2025-26", min_length=1, max_length=40)
    pso_names: list[str] = Field(
        default_factory=lambda: ["PSO1", "PSO2", "PSO3"],
        min_length=3,
        max_length=3,
    )

    @field_validator("subject_name", "subject_code", "academic_term", "academic_year", mode="before")
    @classmethod
    def strip_required(cls, value: str) -> str:
        if isinstance(value, str):
            return value.strip()
        return value

    @field_validator("instructor_name", mode="before")
    @classmethod
    def strip_optional(cls, value: str | None) -> str:
        return (value or "").strip()

    @field_validator("pso_names", mode="after")
    @classmethod
    def normalize_pso_names(cls, names: list[str]) -> list[str]:
        cleaned = [n.strip() or f"PSO{i+1}" for i, n in enumerate(names)]
        return cleaned


class CourseOutcomeItem(BaseModel):
    """Single Course Outcome entry."""

    co_number: int = Field(..., ge=MIN_CO_COUNT, le=MAX_CO_COUNT)
    description: str = Field(..., min_length=1, max_length=600)
    justification: str = Field(default="", max_length=600)

    @field_validator("description", "justification", mode="before")
    @classmethod
    def strip_text(cls, value: str | None) -> str:
        return (value or "").strip()


class MappingConfig(BaseModel):
    """CO-PO-PSO mapping matrix configuration."""

    mode: Literal["syllabus_hours", "direct"] = "syllabus_hours"
    # Keyed by "CO1".."CO6", each value is 15 ints (12 POs + 3 PSOs) in 0..3
    direct_matrix: dict[str, list[int]] = Field(default_factory=dict)

    @field_validator("direct_matrix", mode="after")
    @classmethod
    def validate_matrix_bounds(cls, matrix: dict[str, list[int]]) -> dict[str, list[int]]:
        for co_key, row in matrix.items():
            if len(row) != 15:
                raise ValueError(f"{co_key} mapping row must have exactly 15 entries (12 POs + 3 PSOs).")
            for val in row:
                if val < 0 or val > 3:
                    raise ValueError(f"Mapping strength in {co_key} must be between 0 and 3 (got {val}).")
        return matrix


class SyllabusTopicItem(BaseModel):
    """Single syllabus unit header or topic row."""

    unit_or_subunit: str = Field(..., min_length=1, max_length=40)
    topic_title: str = Field(default="", max_length=500)
    load_type: Literal["Th", "Pr", "Oth", ""] = "Th"
    hours: float = Field(default=0.0, ge=0.0, le=500.0)
    is_unit_header: bool = False
    # 6 flags for CO1..CO6 (0 or 1)
    co_flags: list[int] = Field(default_factory=lambda: [0, 0, 0, 0, 0, 0], min_length=6, max_length=6)
    # 15 flags for PO1..PO12, PSO1..PSO3 (0 or 1)
    po_pso_flags: list[int] = Field(default_factory=lambda: [0] * 15, min_length=15, max_length=15)

    @field_validator("unit_or_subunit", "topic_title", mode="before")
    @classmethod
    def strip_strings(cls, value: str | None) -> str:
        return (value or "").strip()

    @field_validator("co_flags", "po_pso_flags", mode="after")
    @classmethod
    def check_binary_flags(cls, flags: list[int]) -> list[int]:
        for f in flags:
            if f not in (0, 1):
                raise ValueError(f"Topic mapping flags must be 0 or 1 (got {f}).")
        return flags


class AssessmentWeightage(BaseModel):
    """Weightages across the 5 assessment components."""

    midsem: float = Field(default=30.0, ge=0.0, le=500.0)
    assignment: float = Field(default=0.0, ge=0.0, le=500.0)
    lab_tw: float = Field(default=20.0, ge=0.0, le=500.0)
    viva: float = Field(default=30.0, ge=0.0, le=500.0)
    univ_exam: float = Field(default=70.0, ge=0.0, le=500.0)


class MidsemQuestion(BaseModel):
    """Single Midsem question configuration."""

    label: str = Field(..., min_length=1, max_length=20)
    max_marks: float = Field(..., ge=0.0, le=500.0)
    bloom_level: str = Field(default="", max_length=40)
    mapped_co: int = Field(..., ge=MIN_CO_COUNT, le=MAX_CO_COUNT)


class AssignmentConfig(BaseModel):
    """Assignmets-other(0) sheet configuration."""

    tool_name: str = Field(default="GroupAssignment", max_length=120)
    activity_name: str = Field(default="Assignment / Activity", max_length=120)
    max_marks: float = Field(default=0.0, ge=0.0, le=500.0)
    # CO1..CO6 percentages (0..100)
    co_percentages: list[float] = Field(
        default_factory=lambda: [55.0, 30.0, 15.0, 0.0, 0.0, 0.0],
        min_length=6,
        max_length=6,
    )


class LabExperiment(BaseModel):
    """Single Lab/TW experiment configuration."""

    label: str = Field(..., min_length=1, max_length=20)
    max_marks: float = Field(default=10.0, ge=0.0, le=500.0)
    mapped_co: int = Field(..., ge=MIN_CO_COUNT, le=MAX_CO_COUNT)


class BlueprintConfig(BaseModel):
    """Top-level validated configuration payload for generating the Excel blueprint."""

    subject: SubjectInfo
    num_cos: int = Field(default=6, ge=MIN_CO_COUNT, le=MAX_CO_COUNT)
    course_outcomes: list[CourseOutcomeItem] = Field(..., min_length=1, max_length=MAX_CO_COUNT)
    mapping: MappingConfig = Field(default_factory=MappingConfig)
    syllabus_topics: list[SyllabusTopicItem] = Field(default_factory=list, max_length=MAX_TOPICS)
    weightage: AssessmentWeightage = Field(default_factory=AssessmentWeightage)
    midsem_questions: list[MidsemQuestion] = Field(default_factory=list, max_length=MAX_MIDSEM_QUESTIONS)
    assignment: AssignmentConfig = Field(default_factory=AssignmentConfig)
    lab_experiments: list[LabExperiment] = Field(default_factory=list, max_length=MAX_LAB_EXPERIMENTS)
    viva_co_percentages: list[float] = Field(
        default_factory=lambda: [15.0, 25.0, 25.0, 25.0, 5.0, 5.0],
        min_length=6,
        max_length=6,
    )
    univ_co_percentages: list[float] = Field(
        default_factory=lambda: [15.0, 25.0, 25.0, 25.0, 5.0, 5.0],
        min_length=6,
        max_length=6,
    )
    target_attainment: float = Field(default=60.0, ge=1.0, le=100.0)
    skip_students: bool = False
    student_enrollments: list[str] = Field(default_factory=list, max_length=MAX_STUDENTS)

    @model_validator(mode="after")
    def normalize_students(self) -> "BlueprintConfig":
        if self.skip_students:
            self.student_enrollments = []
        else:
            self.student_enrollments = [s.strip() for s in self.student_enrollments if s and s.strip()]
        return self
