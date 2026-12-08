import re
import shutil
from pathlib import Path
from typing import Dict, List, Optional

from config import read_config, write_config
from excel_store import create_workbooks, update_workbooks


EXAMS_DIR = Path("exams")
ARCHIVED_DIRECTORY = "_archived"


def _safe_folder_name(name: str) -> str:
    slug = re.sub(r"[^\w-]+", "-", name.strip(), flags=re.UNICODE).strip(" .-_").lower()
    if not slug:
        raise ValueError("Exam name must contain letters or numbers")
    if slug.upper() in {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        "COM1",
        "COM2",
        "COM3",
        "COM4",
        "COM5",
        "COM6",
        "COM7",
        "COM8",
        "COM9",
        "LPT1",
        "LPT2",
        "LPT3",
        "LPT4",
        "LPT5",
        "LPT6",
        "LPT7",
        "LPT8",
        "LPT9",
    }:
        slug = "exam-" + slug
    return slug[:100]


def create_exam(values: Dict[str, str], exams_dir=EXAMS_DIR) -> Path:
    missing = [
        key
        for key in ("School", "Class", "Shift", "Section", "Exam")
        if not str(values.get(key, "")).strip()
    ]
    if missing:
        raise ValueError("Missing exam information: {}".format(", ".join(missing)))

    exam_root = Path(exams_dir)
    exam_root.mkdir(parents=True, exist_ok=True)
    folder_parts = ["class{}".format(values["Class"])]
    group = str(values.get("Group", "")).strip()
    if group:
        folder_parts.append(group)
    folder_parts.extend(
        (values["Section"], values["Exam"], values["Shift"])
    )
    base_name = _safe_folder_name("-".join(folder_parts))
    folder_name = base_name
    suffix = 2
    while (exam_root / folder_name).exists():
        folder_name = "{}-{}".format(base_name, suffix)
        suffix += 1

    exam_path = exam_root / folder_name
    exam_path.mkdir()
    try:
        settings_path = exam_path / "settings.txt"
        write_config(settings_path, values)
        settings = read_config(settings_path)
        create_workbooks(
            data_dir=exam_path / "data",
            subjects=settings["_Subjects"],
            mark_columns=settings["_Excel"],
            student_count=settings["_StudentCount"],
            optional_subjects=settings["_OptionalSubjects"],
        )
    except Exception:
        shutil.rmtree(exam_path, ignore_errors=True)
        raise
    return exam_path


def update_exam(exam_path, values: Dict[str, str]) -> Optional[Path]:
    exam_path = Path(exam_path)
    settings_path = exam_path / "settings.txt"
    try:
        old_settings = read_config(settings_path)
    except (FileNotFoundError, ValueError):
        old_settings = {}
    staged_settings_path = exam_path / ".settings.pending"
    archive_path = None
    try:
        write_config(staged_settings_path, values)
        new_settings = read_config(staged_settings_path)

        if old_settings:
            workbook_settings_changed = any(
                old_settings[key] != new_settings[key]
                for key in ("_Subjects", "_Excel", "_StudentCount", "_OptionalSubjects")
            )
        else:
            workbook_settings_changed = True
        if workbook_settings_changed:
            archive_path = update_workbooks(
                data_dir=exam_path / "data",
                subjects=new_settings["_Subjects"],
                mark_columns=new_settings["_Excel"],
                student_count=new_settings["_StudentCount"],
                optional_subjects=new_settings["_OptionalSubjects"],
            )

        staged_settings_path.replace(settings_path)
    finally:
        if staged_settings_path.exists():
            staged_settings_path.unlink()
    return archive_path


def list_exams(exams_dir=EXAMS_DIR) -> List[Path]:
    exam_root = Path(exams_dir)
    if not exam_root.exists():
        return []
    return sorted(
        (
            path
            for path in exam_root.iterdir()
            if path.is_dir() and (path / "settings.txt").is_file()
        ),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )


def list_archived_exams(exams_dir=EXAMS_DIR) -> List[Path]:
    archive_root = Path(exams_dir) / ARCHIVED_DIRECTORY
    if not archive_root.exists():
        return []
    return sorted(
        (
            path
            for path in archive_root.iterdir()
            if path.is_dir() and (path / "settings.txt").is_file()
        ),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )


def _next_available_path(parent: Path, folder_name: str) -> Path:
    destination = parent / folder_name
    suffix = 2
    while destination.exists():
        destination = parent / "{}-{}".format(folder_name, suffix)
        suffix += 1
    return destination


def archive_exam(exam_path, exams_dir=EXAMS_DIR) -> Path:
    exam_root = Path(exams_dir).resolve()
    source = Path(exam_path).resolve()
    if (
        source.parent != exam_root
        or source == exam_root / ARCHIVED_DIRECTORY
        or not source.is_dir()
        or not (source / "settings.txt").is_file()
    ):
        raise ValueError("Select an active exam to archive.")

    archive_root = exam_root / ARCHIVED_DIRECTORY
    archive_root.mkdir(parents=True, exist_ok=True)
    destination = _next_available_path(archive_root, source.name)
    return Path(shutil.move(str(source), str(destination)))


def restore_exam(exam_path, exams_dir=EXAMS_DIR) -> Path:
    exam_root = Path(exams_dir).resolve()
    archive_root = exam_root / ARCHIVED_DIRECTORY
    source = Path(exam_path).resolve()
    if (
        source.parent != archive_root
        or not source.is_dir()
        or not (source / "settings.txt").is_file()
    ):
        raise ValueError("Select an archived exam to restore.")

    exam_root.mkdir(parents=True, exist_ok=True)
    destination = _next_available_path(exam_root, source.name)
    return Path(shutil.move(str(source), str(destination)))


def delete_exam(exam_path, exams_dir=EXAMS_DIR) -> Path:
    provided_path = Path(exam_path)
    if provided_path.is_symlink():
        raise ValueError("Symbolic-link exam folders cannot be deleted.")

    exam_root = Path(exams_dir).resolve()
    archive_root = (exam_root / ARCHIVED_DIRECTORY).resolve()
    source = provided_path.resolve()
    if (
        source.parent not in (exam_root, archive_root)
        or source == exam_root
        or source == archive_root
        or not source.is_dir()
        or not (source / "settings.txt").is_file()
    ):
        raise ValueError("Select an active or archived exam to delete.")

    shutil.rmtree(source)
    return source
