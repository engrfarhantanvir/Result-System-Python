import math
from pathlib import Path
from typing import Dict


SETTINGS_PATH = Path("settings.txt")
MARK_DISTRIBUTION_PATH = Path("mark_distribution.xlsx")

NO_GPA_SUBJECT_NAMES = {
    "Physical Education, Health Science and Sports",
    "Career Education",
}


def is_no_gpa_subject(subject: str) -> bool:
    return str(subject).strip().casefold() in {
        item.casefold() for item in NO_GPA_SUBJECT_NAMES
    }


def load_mark_distribution(class_name: str) -> Dict[str, Dict[str, object]]:
    try:
        import pandas as pd

        frame = pd.read_excel(MARK_DISTRIBUTION_PATH, sheet_name=str(class_name).strip())
    except (OSError, ValueError):
        return {}

    required = {
        "Subject Name",
        "Subject Code",
        "Total Marks",
        "Written / Theory",
        "MCQ",
        "Practical",
    }
    if not required.issubset(frame.columns):
        return {}

    distribution = {}
    for _, row in frame.iterrows():
        subject_name = str(row["Subject Name"]).strip()
        if not subject_name:
            continue
        if subject_name == "Bangla 1st Paper":
            key = "Bangla"
            paper = "1st"
        elif subject_name == "Bangla 2nd Paper":
            key = "Bangla"
            paper = "2nd"
        elif subject_name == "English 1st Paper":
            key = "English"
            paper = "1st"
        elif subject_name == "English 2nd Paper":
            key = "English"
            paper = "2nd"
        else:
            key = subject_name
            paper = None

        entry = distribution.setdefault(key, {
            "subject_code": int(row["Subject Code"]),
            "total": 0.0,
            "components": {},
            "papers": {},
        })
        theory = float(row["Written / Theory"]) if not pd.isna(row["Written / Theory"]) else 0.0
        mcq = float(row["MCQ"]) if not pd.isna(row["MCQ"]) else 0.0
        practical = float(row["Practical"]) if not pd.isna(row["Practical"]) else 0.0
        total = float(row["Total Marks"]) if not pd.isna(row["Total Marks"]) else 0.0

        paper_distribution = {}
        if theory > 0:
            paper_distribution["Written"] = theory
        if mcq > 0:
            paper_distribution["MCQ"] = mcq
        if practical > 0:
            paper_distribution["Practical"] = practical

        if paper:
            entry["papers"][paper] = paper_distribution
            entry["total"] += total
        else:
            entry["components"] = paper_distribution
            entry["total"] = total
    return distribution


def load_subject_map(class_name: str) -> Dict[str, str]:
    distribution = load_mark_distribution(class_name)
    code_to_name = {}
    for subject_name, entry in distribution.items():
        code = entry.get("subject_code")
        if code is None:
            continue
        code_to_name[str(code)] = subject_name
    if not code_to_name and str(class_name).strip() in {"6", "7", "8"}:
        code_to_name = {
            "101": "Bangla",
            "107": "English",
            "109": "Mathematics",
            "127": "Science",
            "111": "Religion and Moral Education",
            "150": "Bangladesh and Global Studies",
            "154": "ICT",
            "133": "Physical Education and Health",
            "147": "Physical Education, Health Science and Sports",
            "156": "Career Education",
            "134": "Agricultural Education",
            "151": "Home Science",
            "148": "Arts and Crafts",
            "155": "Work and Life Oriented Education",
        }
    return code_to_name
def get_component_full_mark(class_name: str, subject: str, column_name: str) -> float:
    distribution = load_mark_distribution(class_name).get(subject, {})
    if not distribution:
        return 0.0

    normalized_column = str(column_name).strip().casefold()
    normalized_subject = str(subject).strip().casefold()

    if normalized_subject in {"bangla", "english"}:
        paper = (
            "1st"
            if normalized_column.startswith("1st paper ")
            or normalized_column.startswith("first paper ")
            else "2nd"
        )
        paper_components = distribution.get("papers", {}).get(paper, {})
        if "mcq" in normalized_column:
            return float(paper_components.get("MCQ", 0.0))
        if "cq" in normalized_column or "written" in normalized_column:
            return float(paper_components.get("Written", 0.0))

    components = distribution.get("components", {})
    if "written" in normalized_column:
        return float(components.get("Written", 0.0))
    if "mcq" in normalized_column:
        return float(components.get("MCQ", 0.0))
    if "practical" in normalized_column:
        return float(components.get("Practical", 0.0))
    return 0.0


def read_config(path=SETTINGS_PATH) -> Dict[str, str]:
    settings_path = Path(path)
    if not settings_path.exists():
        raise FileNotFoundError("No settings.txt found")

    settings: Dict[str, str] = {}
    for line_number, raw_line in enumerate(settings_path.read_text(encoding="utf-8").splitlines(), 1):
        line = raw_line.strip()
        if not line:
            continue
        if "=" not in line:
            raise ValueError("Invalid setting on line {}: {}".format(line_number, line))
        key, value = line.split("=", 1)
        settings[key.strip()] = value.strip()

    required = {
        "School",
        "Class",
        "Section",
        "Exam",
        "Number of Students",
        "Subjects",
        "Excel",
        "Totals",
    }
    missing = sorted(required - settings.keys())
    if missing:
        raise ValueError("Missing settings: {}".format(", ".join(missing)))

    subject_separator = "|" if "|" in settings["Subjects"] else ","
    subjects = [
        item.strip()
        for item in settings["Subjects"].split(subject_separator)
        if item.strip()
    ]
    mark_groups = [item.strip() for item in settings["Excel"].split("/") if item.strip()]
    totals = [item.strip() for item in settings["Totals"].split(",") if item.strip()]
    optional_value = settings.get("Optional Subjects", "|".join(subjects))
    optional_separator = "|" if "|" in optional_value else ","
    optional_subjects = [
        item.strip()
        for item in optional_value.split(optional_separator)
        if item.strip()
    ]
    if not subjects:
        raise ValueError("At least one subject is required")
    if len(subjects) != len(mark_groups):
        raise ValueError("Subject count must match Excel mark-column count")
    if len(subjects) != len(totals):
        raise ValueError("Subject count must match Total Marks count")
    if len(set(subjects)) != len(subjects):
        raise ValueError("Subjects must be unique")
    unknown_optional = sorted(set(optional_subjects) - set(subjects))
    if unknown_optional:
        raise ValueError(
            "Optional subjects must be selected subjects: {}".format(
                ", ".join(unknown_optional)
            )
        )

    for item in totals:
        numeric_total = float(item)
        if not math.isfinite(numeric_total) or numeric_total <= 0:
            raise ValueError("Total marks must be finite and greater than zero")

    settings["_Subjects"] = subjects
    settings["_Excel"] = mark_groups
    settings["_Totals"] = totals
    settings["_OptionalSubjects"] = optional_subjects
    settings["_StudentCount"] = int(settings["Number of Students"])
    if settings["_StudentCount"] <= 0:
        raise ValueError("Number of Students must be greater than zero")
    return settings


def write_config(path, values: Dict[str, str]) -> None:
    settings_path = Path(path)
    settings_path.write_text(
        "".join("{}={}\n".format(key, value) for key, value in values.items()),
        encoding="utf-8",
    )
