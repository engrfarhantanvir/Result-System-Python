import math
import re
from functools import lru_cache
from pathlib import Path
from typing import Dict, Optional


SETTINGS_PATH = Path("settings.txt")
MARK_DISTRIBUTION_PATH = Path("mark_distribution.xlsx")

GROUP_OPTIONS = ("Science", "Commerce", "Humanities")


def group_options(class_name: str):
    if str(class_name).strip() in {"9", "10"}:
        return GROUP_OPTIONS
    return ()


def _subject_name_key(subject: str) -> str:
    words = re.findall(r"[a-z0-9]+", str(subject).casefold().replace("&", " and "))
    abbreviations = {"phy": "physical", "edu": "education", "sci": "science"}
    return " ".join(
        abbreviations[word] if word in abbreviations else word
        for word in words
    )


def _continuous_assessment_subject_names():
    try:
        path = MARK_DISTRIBUTION_PATH.resolve()
        modified_ns = path.stat().st_mtime_ns
    except OSError:
        return frozenset()
    return _load_continuous_assessment_subject_names(str(path), modified_ns)


@lru_cache(maxsize=4)
def _load_continuous_assessment_subject_names(path: str, modified_ns: int):
    import pandas as pd

    try:
        if Path(path).stat().st_mtime_ns != modified_ns:
            return _continuous_assessment_subject_names()
    except OSError:
        return frozenset()

    try:
        with pd.ExcelFile(path) as workbook:
            sheets = workbook.sheet_names
    except (OSError, ValueError):
        return frozenset()

    subject_names = set()
    for class_name in sheets:
        frame = _load_distribution_frame(str(class_name))
        if frame is None or "Type" not in frame.columns:
            continue
        continuous_assessment = (
            frame["Type"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.casefold()
            .eq("continuous assessment")
        )
        subject_names.update(
            _subject_name_key(name)
            for name in frame.loc[continuous_assessment, "Subject Name"].dropna()
        )
    return frozenset(subject_names)


def is_no_gpa_subject(subject: str) -> bool:
    return _subject_name_key(subject) in _continuous_assessment_subject_names()


def _load_distribution_frame(class_name: str):
    try:
        import pandas as pd

        frame = pd.read_excel(MARK_DISTRIBUTION_PATH, sheet_name=str(class_name).strip())
    except (OSError, ValueError):
        return None

    required = {
        "Subject Name",
        "Subject Code",
        "Total Marks",
        "Written / Theory",
        "MCQ",
        "Practical",
    }
    if not required.issubset(frame.columns):
        return None
    return frame


def _group_category(group: str) -> str:
    normalized_group = str(group).strip().casefold()
    categories = {
        "science": "Science Group",
        "commerce": "Business Studies Group",
        "business studies": "Business Studies Group",
        "humanities": "Humanities (Arts) Group",
        "humanities (arts)": "Humanities (Arts) Group",
    }
    return categories.get(normalized_group, "")


def _filtered_subject_rows(frame, class_name: str, group: str):
    category_column = "Group / Category"
    if category_column not in frame.columns or not group:
        return frame

    selected_category = _group_category(group)
    if not selected_category:
        return frame

    categories = frame[category_column].fillna("").astype(str).str.strip()
    if str(class_name).strip() == "9":
        visible_categories = {
            "all groups",
            "compulsory (all groups)",
            "compulsory (continuous assessment)",
            selected_category.casefold(),
            "optional / 4th subject",
        }
    else:
        visible_categories = {
            "all groups",
            selected_category.casefold(),
        }
    return frame[categories.str.casefold().isin(visible_categories)]


def load_mark_distribution(class_name: str) -> Dict[str, Dict[str, object]]:
    import pandas as pd

    frame = _load_distribution_frame(class_name)
    if frame is None:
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
            "type": str(row.get("Type", "")).strip(),
            "total": 0.0,
            "components": {},
            "papers": {},
        })
        theory = float(row["Written / Theory"]) if not pd.isna(row["Written / Theory"]) else 0.0
        mcq = float(row["MCQ"]) if not pd.isna(row["MCQ"]) else 0.0
        practical = float(row["Practical"]) if not pd.isna(row["Practical"]) else 0.0
        ca = float(row["CA"]) if "CA" in row and not pd.isna(row["CA"]) else 0.0
        total = float(row["Total Marks"]) if not pd.isna(row["Total Marks"]) else 0.0

        paper_distribution = {}
        if theory > 0:
            paper_distribution["Written"] = theory
        if mcq > 0:
            paper_distribution["MCQ"] = mcq
        if practical > 0:
            paper_distribution["Practical"] = practical
        if str(row.get("Type", "")).strip().casefold() == "continuous assessment":
            paper_distribution["CA"] = ca

        if paper:
            entry["papers"][paper] = paper_distribution
            entry["total"] += total
        else:
            entry["components"] = paper_distribution
            entry["total"] = total
    return distribution


def get_subject_distribution(class_name: str, subject: str) -> Dict[str, object]:
    subject_key = _subject_name_key(subject)
    for name, distribution in load_mark_distribution(class_name).items():
        if _subject_name_key(name) == subject_key:
            return distribution
    return {}


def load_subject_map(class_name: str, group: Optional[str] = None) -> Dict[str, str]:
    if group and str(class_name).strip() in {"9", "10"}:
        frame = _load_distribution_frame(class_name)
        if frame is not None:
            frame = _filtered_subject_rows(frame, class_name, group)
            visible_subjects = set()
            paper_subjects = {
                "Bangla 1st Paper": "Bangla",
                "Bangla 2nd Paper": "Bangla",
                "English 1st Paper": "English",
                "English 2nd Paper": "English",
            }
            for subject_name in frame["Subject Name"]:
                name = str(subject_name).strip()
                visible_subjects.add(paper_subjects.get(name, name))
            return {
                str(entry["subject_code"]): subject_name
                for subject_name, entry in load_mark_distribution(class_name).items()
                if subject_name in visible_subjects
            }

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


def load_fourth_subject_map(
    class_name: str,
    group: Optional[str] = None,
) -> Optional[Dict[str, str]]:
    frame = _load_distribution_frame(class_name)
    if frame is None:
        return None

    if "4th Subject or not" in frame.columns:
        is_fourth = (
            frame["4th Subject or not"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.casefold()
            .eq("optional / 4th subject")
        )
        eligible_rows = frame[is_fourth]
        if group and str(class_name).strip() in {"9", "10"}:
            categories = (
                eligible_rows["Group / Category"]
                .fillna("")
                .astype(str)
                .str.strip()
            )
            visible_categories = {
                "all groups",
                _group_category(group).casefold(),
            }
            eligible_rows = eligible_rows[categories.str.casefold().isin(visible_categories)]
    elif "Group / Category" in frame.columns:
        categories = (
            frame["Group / Category"]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.casefold()
        )
        if str(class_name).strip() in {"9", "10"}:
            eligible_names = {
                "agriculture studies",
                "home science",
                "arts and crafts",
                "music",
            }
            if str(group).strip().casefold() == "science":
                eligible_names.update({"biology", "higher mathematics"})

            visible_categories = {"all groups"}
            group_category = _group_category(group).casefold()
            if group_category:
                visible_categories.add(group_category)

            subject_names = frame["Subject Name"].map(_subject_name_key)
            eligible_rows = frame[
                subject_names.isin(eligible_names)
                & categories.isin(visible_categories)
            ]
        else:
            eligible_rows = frame[categories.eq("optional / 4th subject")]
    else:
        return None

    return {
        str(int(row["Subject Code"])): str(row["Subject Name"]).strip()
        for _, row in eligible_rows.iterrows()
        if str(row["Subject Name"]).strip()
    }


def get_component_full_mark(class_name: str, subject: str, column_name: str) -> float:
    distribution = get_subject_distribution(class_name, subject)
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
    if normalized_column == "ca":
        return float(components.get("CA", 0.0))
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
    optional_value = settings.get(
        "4th Subjects",
        settings.get("Optional Subjects", "|".join(subjects)),
    )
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
            "4th subjects must be selected subjects: {}".format(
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
    group_value = settings.get("Group", "").strip()
    canonical_groups = {group.casefold(): group for group in GROUP_OPTIONS}
    if group_value and group_value.casefold() not in canonical_groups:
        raise ValueError(
            "Group must be Science, Commerce, or Humanities"
        )
    group = canonical_groups.get(group_value.casefold(), "")
    if group and not group_options(settings["Class"]):
        raise ValueError("Group must be empty for classes 6 to 8")
    settings["Group"] = group
    settings["School Address"] = settings.get("School Address", "").strip()
    return settings


def write_config(path, values: Dict[str, str]) -> None:
    settings_path = Path(path)
    settings_path.write_text(
        "".join("{}={}\n".format(key, value) for key, value in values.items()),
        encoding="utf-8",
    )
