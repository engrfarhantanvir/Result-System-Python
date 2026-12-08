from typing import Iterable


def grade_point(marks: Iterable[float], total: float) -> float:
    score = sum(float(mark) for mark in marks)
    total = float(total)
    if score >= 0.80 * total:
        return 5.00
    if score >= 0.70 * total:
        return 4.00
    if score >= 0.60 * total:
        return 3.50
    if score >= 0.50 * total:
        return 3.00
    if score >= 0.40 * total:
        return 2.00
    if score >= 0.33 * total:
        return 1.00
    return 0.00


def grade_name(gp: float) -> str:
    gp = float(gp)
    if gp == 5.00:
        return "A+"
    if gp >= 4.00:
        return "A"
    if gp >= 3.50:
        return "A-"
    if gp >= 3.00:
        return "B"
    if gp >= 2.00:
        return "C"
    if gp >= 1.00:
        return "D"
    return "F"


def optional_subject_mark(mark: float) -> float:
    mark = float(mark)
    return max(mark - 40.0, 0.0)


def calculate_gpa(subject_gps, optional_subject_index=None) -> float:
    subject_gps = [float(gp) for gp in subject_gps]
    if optional_subject_index is None:
        if any(gp == 0 for gp in subject_gps):
            return 0.00
        return round(sum(subject_gps) / len(subject_gps), 2)

    if optional_subject_index < 0 or optional_subject_index >= len(subject_gps):
        raise ValueError("Optional subject index is outside the subject list")

    required_gps = [
        gp
        for index, gp in enumerate(subject_gps)
        if index != optional_subject_index
    ]
    if any(gp == 0 for gp in required_gps):
        return 0.00

    optional_gp = subject_gps[optional_subject_index]
    bonus = max(optional_gp - 2.0, 0.0)
    gpa = (sum(required_gps) + bonus) / len(required_gps)
    return round(min(gpa, 5.00), 2)
