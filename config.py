import math
import re
import json
from functools import lru_cache
from pathlib import Path
from typing import Dict, Optional


SETTINGS_PATH = Path("settings.json")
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


def canonical_subject_name(subject: str) -> str:
    key = _subject_name_key(subject)
    canonical_names = {
        "physical education health science and sports": "Physical Education, Health Science and Sports",
        "bangladesh and global studies": "Bangladesh and Global Studies",
        "history of bangladesh and world civilization": "History of Bangladesh and World Civilization",
        "history of bangladesh and world civil": "History of Bangladesh and World Civilization",
        "ict": "Information and Communication Technology (ICT)",
        "religion": "Religion",
        "religion and moral education": "Religion",
        "islam and moral education": "Religion",
        "hindu religion and moral education": "Religion",
        "buddhist religion and moral education": "Religion",
        "christian religion and moral education": "Religion",
    }
    return canonical_names.get(key, str(subject).strip())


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

    column_aliases = {
        "Written / Theory": "Written",
        "Group / Category": "Group",
        "Theory": "Written",
    }
    for canonical, alias in column_aliases.items():
        if canonical not in frame.columns and alias in frame.columns:
            frame[canonical] = frame[alias]

    if "4th Subject or not" not in frame.columns and "Type" in frame.columns:
        frame["4th Subject or not"] = frame["Type"]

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
        if paper is None and subject_name in {"Bangla", "English"}:
            paper_value = str(row.get("Paper", "")).strip().casefold()
            if paper_value.startswith("1"):
                paper = "1st"
            elif paper_value.startswith("2"):
                paper = "2nd"
        key = canonical_subject_name(key)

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
                if canonical_subject_name(subject_name) in {
                    canonical_subject_name(item) for item in visible_subjects
                }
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


def load_subject_display_map(
    class_name: str,
    group: Optional[str] = None,
) -> Dict[str, str]:
    frame = _load_distribution_frame(class_name)
    if frame is None:
        return load_subject_map(class_name, group)

    if group and str(class_name).strip() in {"9", "10"}:
        frame = _filtered_subject_rows(frame, class_name, group)

    return {
        str(int(row["Subject Code"])): str(row["Subject Name"]).strip()
        for _, row in frame.iterrows()
        if str(row["Subject Name"]).strip()
    }


def load_subject_workbook_names(
    class_name: str,
    group: Optional[str] = None,
) -> Dict[str, str]:
    code_to_subject = load_subject_map(class_name, group)
    code_to_display = load_subject_display_map(class_name, group)
    return {
        subject: code_to_display.get(code, subject)
        for code, subject in code_to_subject.items()
    }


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
            .isin({"optional / 4th subject", "4th subject"})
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
        str(int(row["Subject Code"])): canonical_subject_name(row["Subject Name"])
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


def _derive_school_shortcut(school_name: str) -> str:
    ignored_words = {"a", "an", "and", "of", "the", "for"}
    words = [
        word
        for word in re.findall(r"[A-Za-z0-9]+", str(school_name or "").strip())
        if word.casefold() not in ignored_words
    ]
    return "".join(word[0].upper() for word in words)


def _subject_code(class_name: str, group: str, subject_name: str) -> str:
    code_map = load_subject_map(class_name, group)
    name_to_code = {name.casefold(): code for code, name in code_map.items()}
    return name_to_code.get(str(subject_name).strip().casefold(), "")


def _nested_subjects(settings: Dict[str, object]) -> list:
    subject_entries = settings.get("Subjects")
    if not isinstance(subject_entries, list):
        return []

    subjects = []
    mark_groups = []
    totals = []
    optional_subjects = []
    class_name = str(
        settings.get("Class", {}).get("Name", "")
        if isinstance(settings.get("Class"), dict)
        else settings.get("Class", "")
    )
    group = str(
        settings.get("Class", {}).get("Group", "")
        if isinstance(settings.get("Class"), dict)
        else settings.get("Group", "")
    )

    for entry in subject_entries:
        if not isinstance(entry, dict):
            continue
        name = str(entry.get("Name", "")).strip()
        if not name:
            continue
        subjects.append(name)
        if bool(entry.get("Optional", False)):
            optional_subjects.append(name)
        totals.append(str(entry.get("Total", 0)))

        mark_columns = entry.get("MarkColumns")
        if isinstance(mark_columns, list) and mark_columns:
            mark_groups.append(",".join(str(item) for item in mark_columns))
            continue

        columns = []
        papers = entry.get("Papers")
        if isinstance(papers, list):
            paper_label = name.casefold()
            for paper in papers:
                if not isinstance(paper, dict):
                    continue
                paper_name = str(paper.get("Name", "")).strip()
                prefix = "1st Paper " if paper_name.casefold().startswith("1") else "2nd Paper "
                if paper_label not in {"bangla", "english"}:
                    prefix = paper_name + " " if paper_name else ""
                for component in ("Written", "MCQ", "Practical"):
                    value = float(paper.get(component, 0) or 0)
                    if value <= 0:
                        continue
                    component_name = "CQ" if paper_label == "bangla" and component == "Written" else component
                    columns.append(prefix + component_name)
        else:
            components = entry.get("Components") or {}
            for component in ("Written", "MCQ", "Practical", "CA"):
                value = float(components.get(component, 0) or 0)
                if value > 0:
                    columns.append(component)
        mark_groups.append(",".join(columns))

    return subjects, mark_groups, totals, optional_subjects


def _read_json_settings(settings_path: Path) -> Dict[str, object]:
    try:
        data = json.loads(settings_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError("Invalid settings JSON: {}".format(error)) from error
    if not isinstance(data, dict):
        raise ValueError("settings.json must contain a JSON object")
    return data


def _read_legacy_text_settings(settings_path: Path) -> Dict[str, str]:
    settings: Dict[str, str] = {}
    for line_number, raw_line in enumerate(settings_path.read_text(encoding="utf-8").splitlines(), 1):
        line = raw_line.strip()
        if not line:
            continue
        if "=" not in line:
            raise ValueError("Invalid setting on line {}".format(line_number))
        key, value = line.split("=", 1)
        settings[key.strip()] = value.strip()
    return settings


def read_config(path=SETTINGS_PATH) -> Dict[str, str]:
    settings_path = Path(path)
    if settings_path.suffix.lower() == ".json" and not settings_path.exists():
        legacy_path = settings_path.with_name("settings.txt")
        if legacy_path.exists():
            legacy_settings = _read_legacy_text_settings(legacy_path)
            settings = _normalize_flat_settings(legacy_settings)
            write_config(settings_path, settings)
            legacy_path.unlink()
            return settings
    if settings_path.suffix.lower() == ".txt":
        json_path = settings_path.with_name("settings.json")
        if not settings_path.exists() and json_path.exists():
            settings_path = json_path
        elif settings_path.exists():
            legacy_settings = _read_legacy_text_settings(settings_path)
            settings = _normalize_flat_settings(legacy_settings)
            write_config(json_path, settings)
            settings_path.unlink()
            return settings
    elif not settings_path.exists():
        raise FileNotFoundError("No settings.json found")

    try:
        data = _read_json_settings(settings_path)
    except ValueError:
        text = settings_path.read_text(encoding="utf-8")
        if "=" in text:
            legacy_settings = _read_legacy_text_settings(settings_path)
            settings = _normalize_flat_settings(legacy_settings)
            write_config(settings_path, settings)
            return settings
        raise
    if isinstance(data.get("School"), dict):
        school = data["School"]
        exam = data["Exam"]
        class_info = data["Class"]
        students = data["Students"]
        flat = {
            "School": school.get("Name", ""),
            "School Address": school.get("Address", ""),
            "School Shortcut": school.get("Shortcut", ""),
            "Exam": str(
                exam.get("DisplayName")
                or exam.get("Name", "")
            ).strip(),
            "Year": str(exam.get("Year", "")),
            "Class": str(class_info.get("Name", "")),
            "Group": str(class_info.get("Group", "")),
            "Shift": str(class_info.get("Shift", "")),
            "Section": str(class_info.get("Section", "")),
            "Number of Students": str(students.get("Count", "")),
        }
        flat["Subjects"] = "|".join(
            str(entry.get("Name", "")).strip()
            for entry in data.get("Subjects", [])
            if isinstance(entry, dict)
        )
        subjects, mark_groups, totals, optional_subjects = _nested_subjects(data)
        flat["Excel"] = "/".join(mark_groups)
        flat["Totals"] = ",".join(totals)
        flat["4th Subjects"] = "|".join(optional_subjects)
        rules = data.get("Rules", {})
        if not isinstance(rules, dict):
            raise ValueError("Invalid exam rules settings")
        flat["Individual Component Pass Required"] = rules.get(
            "RequireIndividualComponentPass",
            False,
        )
        settings = _normalize_flat_settings(flat)
        settings["_SubjectDefinitions"] = data.get("Subjects", [])
        return settings

    return _normalize_flat_settings(data)


def _normalize_flat_settings(settings: Dict[str, object]) -> Dict[str, str]:
    settings = {str(key): str(value) for key, value in settings.items()}
    required = {"School", "Class", "Section", "Exam", "Number of Students", "Subjects", "Excel", "Totals"}
    missing = sorted(required - settings.keys())
    if missing:
        raise ValueError("Missing settings: {}".format(", ".join(missing)))

    subject_separator = "|" if "|" in settings["Subjects"] else ","
    subjects = [item.strip() for item in settings["Subjects"].split(subject_separator) if item.strip()]
    mark_groups = [item.strip() for item in settings["Excel"].split("/") if item.strip()]
    totals = [item.strip() for item in settings["Totals"].split(",") if item.strip()]
    optional_value = settings.get("4th Subjects", settings.get("Optional Subjects", "|".join(subjects)))
    optional_separator = "|" if "|" in optional_value else ","
    optional_subjects = [item.strip() for item in optional_value.split(optional_separator) if item.strip()]
    if not subjects:
        raise ValueError("At least one subject is required")
    if len(subjects) != len(mark_groups) or len(subjects) != len(totals):
        raise ValueError("Subject count must match Excel mark-column count and Totals")
    if len(set(subjects)) != len(subjects):
        raise ValueError("Subjects must be unique")
    unknown_optional = sorted(set(optional_subjects) - set(subjects))
    if unknown_optional:
        raise ValueError("4th subjects must be selected subjects: {}".format(", ".join(unknown_optional)))
    for item in totals:
        numeric_total = float(item)
        if not math.isfinite(numeric_total) or numeric_total <= 0:
            raise ValueError("Total marks must be finite and greater than zero")

    settings["_Subjects"] = subjects
    settings["_Excel"] = mark_groups
    settings["_Totals"] = totals
    settings["_OptionalSubjects"] = optional_subjects
    settings["_StudentCount"] = int(settings["Number of Students"])
    require_individual_component_pass = _parse_boolean_setting(
        settings.get("Individual Component Pass Required", False),
        "Individual Component Pass Required",
    )
    settings["Individual Component Pass Required"] = (
        "true" if require_individual_component_pass else "false"
    )
    settings["_RequireIndividualComponentPass"] = require_individual_component_pass
    if settings["_StudentCount"] <= 0:
        raise ValueError("Number of Students must be greater than zero")
    group_value = settings.get("Group", "").strip()
    canonical_groups = {group.casefold(): group for group in GROUP_OPTIONS}
    if group_value and group_value.casefold() not in canonical_groups:
        raise ValueError("Group must be Science, Commerce, or Humanities")
    group = canonical_groups.get(group_value.casefold(), "")
    if group and not group_options(settings["Class"]):
        raise ValueError("Group must be empty for classes 6 to 8")
    settings["Group"] = group
    settings["School Address"] = settings.get("School Address", "").strip()
    settings["School Shortcut"] = (
        settings.get("School Shortcut", "").strip().upper()
        or _derive_school_shortcut(settings["School"])
    )
    settings["Group Shortcut"] = group[:3].upper()
    year = settings.get("Year", "").strip()
    exam_match = re.match(r"^(.*)-(\d{4})$", settings["Exam"])
    if exam_match and not year:
        year = exam_match.group(2)
    if year and not re.fullmatch(r"\d{4}", year):
        raise ValueError("Year must be a four-digit number")
    settings["Year"] = year
    return settings


def _parse_boolean_setting(value, name: str) -> bool:
    if isinstance(value, bool):
        return value
    normalized = str(value).strip().casefold()
    if normalized in {"true", "1", "yes", "on"}:
        return True
    if normalized in {"false", "0", "no", "off", ""}:
        return False
    raise ValueError("{} must be true or false".format(name))


def write_config(path, values: Dict[str, object]) -> None:
    settings_path = Path(path)
    if settings_path.suffix.lower() == ".txt":
        settings_path = settings_path.with_name("settings.json")
        legacy_path = Path(path)
        if legacy_path.exists():
            legacy_path.unlink()

    flat = {str(key): value for key, value in values.items()}
    subject_value = str(flat.get("Subjects", ""))
    subject_separator = "|" if "|" in subject_value else ","
    subject_names = [
        item.strip()
        for item in subject_value.split(subject_separator)
        if item.strip()
    ]
    mark_groups = [
        item.strip()
        for item in str(flat.get("Excel", "")).split("/")
        if item.strip()
    ]
    totals = [
        item.strip()
        for item in str(flat.get("Totals", "")).split(",")
        if item.strip()
    ]
    optional_value = str(flat.get("4th Subjects", flat.get("Optional Subjects", "")))
    optional_subjects = set(
        item.strip()
        for item in optional_value.replace("|", ",").split(",")
        if item.strip()
    )
    require_individual_component_pass = _parse_boolean_setting(
        flat.get("Individual Component Pass Required", False),
        "Individual Component Pass Required",
    )

    subject_definitions = []
    class_name = str(flat.get("Class", ""))
    group = str(flat.get("Group", ""))
    code_map = load_subject_map(class_name, group)
    name_to_code = {name.casefold(): code for code, name in code_map.items()}

    for index, subject_name in enumerate(subject_names):
        total = float(totals[index]) if index < len(totals) else 0.0
        columns = mark_groups[index] if index < len(mark_groups) else ""
        distribution = get_subject_distribution(class_name, subject_name)
        papers_distribution = distribution.get("papers", {}) if distribution else {}
        subject_definition = {
            "Name": subject_name,
            "Code": name_to_code.get(subject_name.casefold(), ""),
            "Optional": subject_name in optional_subjects,
            "MarkColumns": [
                item.strip()
                for item in columns.split(",")
                if item.strip()
            ],
        }

        if papers_distribution:
            papers = []
            for paper_key, paper_name in (("1st", "1st Paper"), ("2nd", "2nd Paper")):
                paper_distribution = papers_distribution.get(paper_key, {})
                written = float(paper_distribution.get("Written", 0) or 0)
                mcq = float(paper_distribution.get("MCQ", 0) or 0)
                practical = float(paper_distribution.get("Practical", 0) or 0)
                paper_total = written + mcq + practical
                if paper_total > 0:
                    papers.append({
                        "Name": paper_name,
                        "Written": int(written) if written.is_integer() else written,
                        "MCQ": int(mcq) if mcq.is_integer() else mcq,
                        "Practical": int(practical) if practical.is_integer() else practical,
                        "Total": int(paper_total) if paper_total.is_integer() else paper_total,
                    })
            subject_definition["Papers"] = papers
            subject_definition["Components"] = None
        else:
            components = distribution.get("components", {}) if distribution else {}
            subject_definition["Papers"] = None
            subject_definition["Components"] = {
                key: int(value) if float(value).is_integer() else value
                for key, value in components.items()
                if float(value) > 0
            }
        subject_definition["Total"] = int(total) if total.is_integer() else total
        subject_definitions.append(subject_definition)

    year = str(flat.get("Year", "")).strip()
    exam_name = str(flat.get("Exam", "")).strip()
    exam_match = re.match(r"^(.*)-(\d{4})$", exam_name)
    if exam_match and not year:
        year = exam_match.group(2)
    display_name = exam_name
    if year and not display_name.endswith("-" + year):
        display_name = "{}-{}".format(re.sub(r"-\d{4}$", "", display_name).strip(), year)

    school_name = str(flat.get("School", "")).strip()
    group_name = str(flat.get("Group", "")).strip()
    nested = {
        "School": {
            "Name": school_name,
            "Address": str(flat.get("School Address", "")).strip(),
            "Shortcut": str(flat.get("School Shortcut", "")).strip().upper()
            or _derive_school_shortcut(school_name),
        },
        "Exam": {
            "Name": re.sub(r"-\d{4}$", "", exam_name).strip(),
            "Year": int(year) if re.fullmatch(r"\d{4}", year) else year,
            "DisplayName": display_name,
        },
        "Class": {
            "Name": str(flat.get("Class", "")).strip(),
            "Group": group_name,
            "Shift": str(flat.get("Shift", "")).strip(),
            "Section": str(flat.get("Section", "")).strip(),
        },
        "Students": {
            "Count": int(flat.get("Number of Students", 0)),
        },
        "Subjects": subject_definitions,
        "Rules": {
            "RequireIndividualComponentPass": require_individual_component_pass,
        },
        "Workbook": {
            "Version": 2,
        },
    }
    settings_path.parent.mkdir(parents=True, exist_ok=True)
    settings_path.write_text(
        json.dumps(nested, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
