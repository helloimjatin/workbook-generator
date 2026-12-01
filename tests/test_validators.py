"""Unit tests for Pydantic models and academic validation logic."""

import pytest
from pydantic import ValidationError

from app.models import (
    AssessmentWeightage,
    AssignmentConfig,
    BlueprintConfig,
    CourseOutcomeItem,
    LabExperiment,
    MappingConfig,
    MidsemQuestion,
    SubjectInfo,
    SyllabusTopicItem,
)
from app.validators import validate_blueprint_config


def make_valid_config(num_cos: int = 4) -> BlueprintConfig:
    cos = [
        CourseOutcomeItem(co_number=i, description=f"CO{i} description", justification=f"CO{i} justification")
        for i in range(1, num_cos + 1)
    ]
    pcts = [100.0 / num_cos if i < num_cos else 0.0 for i in range(6)]
    return BlueprintConfig(
        subject=SubjectInfo(
            instructor_name="Prof. Test",
            subject_name="Data Structures",
            subject_code="3130702",
            academic_term="ODD",
            academic_year="2025-26",
        ),
        num_cos=num_cos,
        course_outcomes=cos,
        mapping=MappingConfig(mode="syllabus_hours"),
        syllabus_topics=[
            SyllabusTopicItem(
                unit_or_subunit="1.1",
                topic_title="Arrays and Lists",
                load_type="Th",
                hours=6,
                co_flags=[1, 0, 0, 0, 0, 0],
                po_pso_flags=[1, 1, 0] + [0] * 12,
            )
        ],
        weightage=AssessmentWeightage(),
        midsem_questions=[
            MidsemQuestion(label=f"Q.{i}", max_marks=30.0 / num_cos, bloom_level="Apply", mapped_co=i)
            for i in range(1, num_cos + 1)
        ],
        lab_experiments=[
            LabExperiment(label=f"EXP{i}", max_marks=10.0, mapped_co=((i - 1) % num_cos) + 1)
            for i in range(1, 5)
        ],
        viva_co_percentages=pcts,
        univ_co_percentages=pcts,
        target_attainment=60.0,
        skip_students=True,
    )


def test_valid_config_passes():
    cfg = make_valid_config(4)
    report = validate_blueprint_config(cfg)
    assert report.is_valid
    assert report.errors == []


def test_empty_subject_fails_model():
    with pytest.raises(ValidationError):
        SubjectInfo(subject_name="   ", subject_code="3130702")


def test_co_count_bounds():
    with pytest.raises(ValidationError):
        make_valid_config(7)
    cfg = make_valid_config(4)
    with pytest.raises(ValidationError):
        BlueprintConfig(**(cfg.model_dump() | {"num_cos": 0}))


def test_duplicate_student_enrollments_rejected():
    cfg = make_valid_config(3)
    cfg.skip_students = False
    cfg.student_enrollments = ["220130107001", "220130107002", "220130107001"]
    report = validate_blueprint_config(cfg)
    assert not report.is_valid
    assert any("Duplicate" in err for err in report.errors)


def test_univ_exam_pct_must_total_100():
    cfg = make_valid_config(3)
    cfg.univ_co_percentages = [50.0, 25.0, 10.0, 0.0, 0.0, 0.0]
    report = validate_blueprint_config(cfg)
    assert not report.is_valid
    assert any("University Exam" in err for err in report.errors)


def test_custom_weightage_produces_scheme_warning_but_valid():
    cfg = make_valid_config(4)
    cfg.weightage = AssessmentWeightage(midsem=20, assignment=10, lab_tw=20, viva=20, univ_exam=50)
    cfg.assignment = AssignmentConfig(max_marks=10, co_percentages=[25, 25, 25, 25, 0, 0])
    report = validate_blueprint_config(cfg)
    assert report.is_valid
    assert any("reference GTU scheme" in w for w in report.warnings)


def test_placeholder_co_description_produces_warning():
    cfg = make_valid_config(6)
    cfg.course_outcomes[4].description = "sample 1"
    cfg.course_outcomes[5].description = "sample 2"
    report = validate_blueprint_config(cfg)
    assert report.is_valid
    assert any("placeholder" in w.lower() and "CO5" in w for w in report.warnings)
    assert any("placeholder" in w.lower() and "CO6" in w for w in report.warnings)
