"""Domain validation and academic warning checks for BlueprintConfig."""

from dataclasses import dataclass, field
from app.config import REFERENCE_WEIGHTS
from app.models import BlueprintConfig


@dataclass
class ValidationReport:
    """Validation result separating blocking errors from non-blocking warnings."""

    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def is_valid(self) -> bool:
        return len(self.errors) == 0


def validate_blueprint_config(cfg: BlueprintConfig) -> ValidationReport:
    """Validate academic consistency, duplicate students, CO bounds, and weightage sums."""
    report = ValidationReport()
    k = cfg.num_cos

    # 1. Course outcomes completeness and numbering
    if len(cfg.course_outcomes) != k:
        report.errors.append(
            f"Expected {k} Course Outcome entries, but received {len(cfg.course_outcomes)}."
        )
    seen_cos = set()
    for co in cfg.course_outcomes:
        if co.co_number in seen_cos:
            report.errors.append(f"Duplicate Course Outcome number CO{co.co_number}.")
        seen_cos.add(co.co_number)
        if co.co_number > k:
            report.errors.append(f"CO{co.co_number} exceeds configured CO count ({k}).")
        if not co.description.strip():
            report.errors.append(f"CO{co.co_number} description cannot be empty.")
        else:
            desc_lower = co.description.strip().lower()
            if desc_lower in {"sample", "sample 1", "sample 2", "todo", "tbd", "placeholder", "test"} or desc_lower.startswith("sample "):
                report.warnings.append(
                    f"CO{co.co_number} description ('{co.description.strip()}') looks like placeholder text. "
                    "Replace it with a subject-specific Course Outcome statement."
                )

    # 2. Direct mapping matrix checks
    if cfg.mapping.mode == "direct":
        for i in range(1, k + 1):
            key = f"CO{i}"
            row = cfg.mapping.direct_matrix.get(key)
            if row is None:
                report.errors.append(f"Missing PO/PSO mapping row for {key}.")

    # 3. Syllabus checks
    non_header_topics = [t for t in cfg.syllabus_topics if not t.is_unit_header]
    if cfg.mapping.mode == "syllabus_hours" and len(non_header_topics) == 0:
        report.warnings.append(
            "No syllabus topics entered while mapping mode is set to 'Syllabus Topic Hours'. "
            "The CO-PO-PSO matrix will stay empty until syllabus topics are filled in Excel."
        )
    for idx, t in enumerate(cfg.syllabus_topics, start=1):
        if t.hours < 0:
            report.errors.append(f"Syllabus row {idx} ({t.unit_or_subunit}) has negative hours.")

    # 4. Midsem questions validation
    if cfg.weightage.midsem > 0 and len(cfg.midsem_questions) == 0:
        report.errors.append("Midsem weightage is greater than 0, so at least 1 Midsem question is required.")
    for q in cfg.midsem_questions:
        if q.mapped_co > k:
            report.errors.append(
                f"Midsem question '{q.label}' maps to CO{q.mapped_co}, but only {k} COs are active."
            )
    q_total = sum(q.max_marks for q in cfg.midsem_questions)
    if cfg.midsem_questions and abs(q_total - cfg.weightage.midsem) > 0.01:
        report.warnings.append(
            f"Midsem question max marks total ({q_total:g}) differs from configured Midsem weightage ({cfg.weightage.midsem:g})."
        )

    # 5. Lab/TW experiments validation
    if cfg.weightage.lab_tw > 0 and len(cfg.lab_experiments) == 0:
        report.errors.append("Lab/Tutorial weightage is greater than 0, so at least 1 experiment is required.")
    for exp in cfg.lab_experiments:
        if exp.mapped_co > k:
            report.errors.append(
                f"Lab experiment '{exp.label}' maps to CO{exp.mapped_co}, but only {k} COs are active."
            )

    # 6. Viva CO % validation
    if cfg.weightage.viva > 0:
        viva_sum = sum(cfg.viva_co_percentages[:k])
        if abs(viva_sum - 100.0) > 0.05:
            report.errors.append(
                f"Viva active CO distribution (CO1–CO{k}) must total 100% (currently {viva_sum:.2f}%)."
            )
        if any(p < 0 for p in cfg.viva_co_percentages[:k]):
            report.errors.append("Viva CO percentages cannot be negative.")

    # 7. University Exam CO % validation
    if cfg.weightage.univ_exam > 0:
        univ_sum = sum(cfg.univ_co_percentages[:k])
        if abs(univ_sum - 100.0) > 0.05:
            report.errors.append(
                f"University Exam active CO distribution (CO1–CO{k}) must total 100% (currently {univ_sum:.2f}%)."
            )
        if any(p < 0 for p in cfg.univ_co_percentages[:k]):
            report.errors.append("University Exam CO percentages cannot be negative.")

    # 8. Assignment validation
    if cfg.weightage.assignment > 0:
        assgn_sum = sum(cfg.assignment.co_percentages[:k])
        if abs(assgn_sum - 100.0) > 0.05:
            report.errors.append(
                f"Assignment active CO distribution (CO1–CO{k}) must total 100% (currently {assgn_sum:.2f}%)."
            )
        if abs(cfg.assignment.max_marks - cfg.weightage.assignment) > 0.01:
            report.warnings.append(
                f"Assignment max marks ({cfg.assignment.max_marks:g}) differs from Assignment weightage ({cfg.weightage.assignment:g})."
            )

    # 9. Academic scheme weightage check (warning if differs from 150-mark GTU scheme)
    total_w = (
        cfg.weightage.midsem
        + cfg.weightage.assignment
        + cfg.weightage.lab_tw
        + cfg.weightage.viva
        + cfg.weightage.univ_exam
    )
    if total_w <= 0:
        report.errors.append("Total assessment weightage across all tools must be greater than 0.")
    ref_total = sum(REFERENCE_WEIGHTS.values())
    if abs(total_w - ref_total) > 0.01:
        report.warnings.append(
            f"Total assessment weightage is {total_w:g} (reference GTU scheme is {ref_total:g}: "
            "Midsem 30, Assignment 0, Lab/TW 20, Viva 30, Univ.Exam 70)."
        )

    # 10. Duplicate student enrollment numbers
    if not cfg.skip_students and cfg.student_enrollments:
        seen = {}
        dups = []
        for enr in cfg.student_enrollments:
            key = enr.strip().upper()
            seen[key] = seen.get(key, 0) + 1
            if seen[key] == 2:
                dups.append(enr)
        if dups:
            sample = ", ".join(dups[:5])
            suffix = f" (+{len(dups) - 5} more)" if len(dups) > 5 else ""
            report.errors.append(f"Duplicate student enrollment numbers found: {sample}{suffix}.")

    return report
