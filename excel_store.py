import math
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation


DATA_DIR = Path("data")


def _roll_key(value):
    try:
        numeric = float(value)
        if math.isfinite(numeric) and numeric.is_integer() and numeric > 0:
            return int(numeric)
        return str(value).strip()
    except (TypeError, ValueError):
        return str(value).strip()


def _rolls_are_valid(values):
    for value in values:
        try:
            numeric = float(value)
        except (TypeError, ValueError):
            return False
        if not math.isfinite(numeric) or not numeric.is_integer() or numeric <= 0:
            return False
    return True


def subject_filename(subject: str) -> str:
    return subject.strip().replace(" ", "_").lower() + ".xlsx"


def _apply_mark_validation(workbook_path, columns, student_count):
    workbook = load_workbook(workbook_path)
    worksheet = workbook.active
    worksheet.data_validations.dataValidation = []
    validation = DataValidation(
        type="decimal",
        operator="greaterThanOrEqual",
        formula1="0",
    )
    validation.error = "Enter a number greater than or equal to zero."
    validation.errorTitle = "Invalid mark"
    worksheet.add_data_validation(validation)
    for column_index in range(2, len(columns) + 2):
        column_letter = worksheet.cell(row=1, column=column_index).column_letter
        validation.add("{}2:{}{}".format(column_letter, column_letter, student_count + 1))
    workbook.save(workbook_path)


def _apply_optional_validation(workbook_path, optional_subjects, student_count):
    workbook = load_workbook(workbook_path)
    worksheet = workbook.active
    worksheet.data_validations.dataValidation = []
    if optional_subjects:
        validation = DataValidation(
            type="list",
            formula1='"{}"'.format(",".join(optional_subjects)),
            allow_blank=False,
        )
        validation.error = "Choose an optional subject from the configured list."
        validation.errorTitle = "Invalid optional subject"
        worksheet.add_data_validation(validation)
        validation.add("C2:C{}".format(student_count + 1))
    workbook.save(workbook_path)


def create_workbooks(
    data_dir=DATA_DIR,
    subjects: List[str] = None,
    mark_columns: List[str] = None,
    student_count: int = None,
    optional_subjects: List[str] = None,
) -> None:
    if subjects is None or mark_columns is None or student_count is None:
        raise ValueError("Subjects, mark columns, and student count are required")
    if len(subjects) != len(mark_columns):
        raise ValueError("Subject count must match mark-column count")
    optional_subjects = optional_subjects or []
    unknown_optional = sorted(set(optional_subjects) - set(subjects))
    if unknown_optional:
        raise ValueError(
            "Optional subjects must be selected subjects: {}".format(
                ", ".join(unknown_optional)
            )
        )

    data_path = Path(data_dir)
    data_path.mkdir(parents=True, exist_ok=True)

    rolls = list(range(1, student_count + 1))
    for subject, column_string in zip(subjects, mark_columns):
        columns = [column.strip() for column in column_string.split(",") if column.strip()]
        if not columns:
            raise ValueError("Subject {} has no mark columns".format(subject))
        frame = pd.DataFrame(columns=["Roll"] + columns)
        frame["Roll"] = rolls
        destination = data_path / subject_filename(subject)
        if not destination.exists():
            frame.to_excel(destination, index=False)
        _apply_mark_validation(destination, columns, student_count)

    names_path = data_path / "names.xlsx"
    if not names_path.exists():
        pd.DataFrame({
            "Roll": rolls,
            "Name": [None] * student_count,
            "Optional": [None] * student_count,
        }).to_excel(names_path, index=False)
    if optional_subjects:
        _apply_optional_validation(names_path, optional_subjects, student_count)


def update_workbooks(
    data_dir,
    subjects: List[str],
    mark_columns: List[str],
    student_count: int,
    optional_subjects: List[str],
) -> Optional[Path]:
    if len(subjects) != len(mark_columns):
        raise ValueError("Subject count must match mark-column count")
    if student_count <= 0:
        raise ValueError("Student count must be greater than zero")
    unknown_optional = sorted(set(optional_subjects) - set(subjects))
    if unknown_optional:
        raise ValueError(
            "Optional subjects must be selected subjects: {}".format(
                ", ".join(unknown_optional)
            )
        )

    data_path = Path(data_dir)
    data_path.mkdir(parents=True, exist_ok=True)
    names_path = data_path / "names.xlsx"
    old_names = pd.read_excel(names_path) if names_path.exists() else pd.DataFrame()
    existing_rows = []
    existing_rolls = []
    for _, row in old_names.iterrows():
        try:
            numeric_roll = float(row["Roll"])
        except (KeyError, TypeError, ValueError):
            raise ValueError("Cannot preserve roster: names.xlsx contains an invalid Roll")
        if not math.isfinite(numeric_roll) or not numeric_roll.is_integer() or numeric_roll <= 0:
            raise ValueError("Cannot preserve roster: names.xlsx contains an invalid Roll")
        roll = int(numeric_roll)
        if roll in existing_rolls:
            raise ValueError("Cannot preserve roster: names.xlsx contains duplicate rolls")
        existing_rolls.append(roll)
        existing_rows.append(row)

    workbook_paths = list(data_path.glob("*.xlsx"))
    active_rows = existing_rows[:student_count]
    active_rolls = existing_rolls[:student_count]
    next_roll = max(existing_rolls, default=0) + 1
    while len(active_rolls) < student_count:
        active_rolls.append(next_roll)
        active_rows.append(None)
        next_roll += 1

    names_frame = pd.DataFrame({
        "Roll": active_rolls,
        "Name": [
            row.get("Name") if row is not None and "Name" in row.index else None
            for row in active_rows
        ],
        "Optional": [
            row.get("Optional")
            if row is not None and "Optional" in row.index
            else None
            for row in active_rows
        ],
    })
    staged_frames = {}
    for subject, column_string in zip(subjects, mark_columns):
        columns = [column.strip() for column in column_string.split(",") if column.strip()]
        if not columns:
            raise ValueError("Subject {} has no mark columns".format(subject))
        workbook_path = data_path / subject_filename(subject)
        old_frame = pd.read_excel(workbook_path) if workbook_path.exists() else pd.DataFrame()
        old_by_roll = {}
        if not old_frame.empty:
            if "Roll" not in old_frame.columns:
                raise ValueError(
                    "Cannot preserve marks: {}.xlsx is missing its Roll column".format(subject)
                )
            for _, row in old_frame.iterrows():
                try:
                    numeric_roll = float(row["Roll"])
                except (TypeError, ValueError):
                    raise ValueError(
                        "Cannot preserve marks: {}.xlsx contains an invalid Roll".format(subject)
                    )
                if (
                    not math.isfinite(numeric_roll)
                    or not numeric_roll.is_integer()
                    or numeric_roll <= 0
                ):
                    raise ValueError(
                        "Cannot preserve marks: {}.xlsx contains an invalid Roll".format(subject)
                    )
                roll = int(numeric_roll)
                if roll in old_by_roll:
                    raise ValueError(
                        "Cannot preserve marks: {}.xlsx contains duplicate rolls".format(subject)
                    )
                old_by_roll[roll] = row

        frame_data = {"Roll": active_rolls}
        for column in columns:
            frame_data[column] = [
                old_by_roll[roll].get(column)
                if roll in old_by_roll and column in old_by_roll[roll].index
                else None
                for roll in active_rolls
            ]
        staged_frames[workbook_path] = (pd.DataFrame(frame_data), columns)

    archive_path = None
    if workbook_paths:
        archive_root = data_path / "archive"
        archive_root.mkdir(exist_ok=True)
        archive_name = datetime.now().strftime("%Y%m%d-%H%M%S")
        archive_path = archive_root / archive_name
        suffix = 2
        while archive_path.exists():
            archive_path = archive_root / "{}-{}".format(
                datetime.now().strftime("%Y%m%d-%H%M%S"), suffix
            )
            suffix += 1
        archive_path.mkdir()
        for workbook_path in workbook_paths:
            shutil.copy2(workbook_path, archive_path / workbook_path.name)

    original_names = {path.name for path in workbook_paths}
    staging_path = Path(tempfile.mkdtemp(prefix=".edit-", dir=str(data_path)))
    staged_workbooks = []
    try:
        staged_names_path = staging_path / names_path.name
        names_frame.to_excel(staged_names_path, index=False)
        _apply_optional_validation(
            staged_names_path,
            optional_subjects,
            student_count,
        )
        staged_workbooks.append(staged_names_path)
        for workbook_path, (frame, columns) in staged_frames.items():
            staged_workbook_path = staging_path / workbook_path.name
            frame.to_excel(staged_workbook_path, index=False)
            _apply_mark_validation(
                staged_workbook_path,
                columns,
                student_count,
            )
            staged_workbooks.append(staged_workbook_path)

        for staged_workbook in staged_workbooks:
            shutil.copy2(staged_workbook, data_path / staged_workbook.name)
    except Exception:
        try:
            if archive_path is not None:
                for archived_workbook in archive_path.glob("*.xlsx"):
                    shutil.copy2(
                        archived_workbook,
                        data_path / archived_workbook.name,
                    )
            for staged_workbook in staged_workbooks:
                destination = data_path / staged_workbook.name
                if staged_workbook.name not in original_names and destination.exists():
                    destination.unlink()
        except OSError as rollback_error:
            raise RuntimeError(
                "Workbook update failed; the pre-edit copies remain in {}. "
                "Automatic restoration also failed: {}".format(
                    archive_path, rollback_error
                )
            ) from rollback_error
        raise
    finally:
        shutil.rmtree(staging_path, ignore_errors=True)

    return archive_path


def read_workbooks(
    data_dir=DATA_DIR,
    subjects: List[str] = None,
) -> Dict[str, pd.DataFrame]:
    if subjects is None:
        raise ValueError("Subjects are required")
    data_path = Path(data_dir)
    names_path = data_path / "names.xlsx"
    if not names_path.exists():
        raise FileNotFoundError("Missing {}".format(names_path))

    frames = {"names": pd.read_excel(names_path)}
    for subject in subjects:
        path = data_path / subject_filename(subject)
        if not path.exists():
            raise FileNotFoundError("Missing {}".format(path))
        frames[subject] = pd.read_excel(path)
    return frames


def entry_status(
    data_dir=DATA_DIR,
    subjects: List[str] = None,
    mark_columns: List[str] = None,
    totals: List[str] = None,
    student_count: int = None,
    optional_subjects: List[str] = None,
) -> List[str]:
    if subjects is None:
        raise ValueError("Subjects are required")
    data_path = Path(data_dir)
    response = []
    subject_frames = {}

    if mark_columns is None:
        mark_columns = [None] * len(subjects)
    if totals is None:
        totals = [None] * len(subjects)

    for subject, column_string, total in zip(subjects, mark_columns, totals):
        path = data_path / subject_filename(subject)
        if not path.exists():
            response.append("Missing workbook for " + subject)
            continue
        frame = pd.read_excel(path)
        subject_frames[subject] = frame
        errors = []
        if student_count is not None and len(frame) != student_count:
            errors.append(
                "expected {} student rows, found {}".format(student_count, len(frame))
            )
        if "Roll" not in frame.columns:
            errors.append("missing Roll column")
        else:
            rolls = frame["Roll"]
            if rolls.isna().any():
                errors.append("missing student roll")
            elif not _rolls_are_valid(rolls):
                errors.append("invalid student roll")
            elif rolls.map(_roll_key).duplicated().any():
                errors.append("duplicate student roll")
        if column_string:
            columns = [column.strip() for column in column_string.split(",") if column.strip()]
            missing_columns = [column for column in columns if column not in frame.columns]
            if missing_columns:
                errors.append("missing columns: {}".format(", ".join(missing_columns)))
            else:
                for row_index, row in frame.iterrows():
                    marks = []
                    for column in columns:
                        value = row[column]
                        if pd.isna(value):
                            errors.append("missing mark in row {}".format(row_index + 2))
                            break
                        try:
                            mark = float(value)
                        except (TypeError, ValueError):
                            errors.append("invalid mark in row {}".format(row_index + 2))
                            break
                        if mark < 0:
                            errors.append("negative mark in row {}".format(row_index + 2))
                            break
                        marks.append(mark)
                    if total is not None and len(marks) == len(columns):
                        if sum(marks) > float(total):
                            errors.append(
                                "marks exceed total {} in row {}".format(total, row_index + 2)
                            )
                            break
        if errors:
            response.append("{}: {}".format(subject, "; ".join(errors)))
        else:
            response.append("All data is present in " + subject)

    names_path = data_path / "names.xlsx"
    if not names_path.exists():
        response.append("Missing workbook for Names")
    else:
        names = pd.read_excel(names_path)
        errors = []
        if student_count is not None and len(names) != student_count:
            errors.append(
                "expected {} student rows, found {}".format(student_count, len(names))
            )
        for column in ("Roll", "Name"):
            if column not in names.columns:
                errors.append("missing {} column".format(column))
        if "Roll" in names.columns:
            rolls = names["Roll"]
            if rolls.isna().any():
                errors.append("missing student roll")
            elif not _rolls_are_valid(rolls):
                errors.append("invalid student roll")
            elif rolls.map(_roll_key).duplicated().any():
                errors.append("duplicate student roll")
        if "Name" in names.columns:
            missing_names = [
                str(index + 2)
                for index, value in names["Name"].items()
                if pd.isna(value) or not str(value).strip()
            ]
            if missing_names:
                errors.append("missing student name in row {}".format(", ".join(missing_names)))
        if optional_subjects and "Optional" not in names.columns:
            errors.append("missing Optional column")
        if "Optional" in names.columns:
            optional_values = names["Optional"]
            invalid_values = []
            for index, value in optional_values.items():
                if optional_subjects:
                    if pd.isna(value) or str(value).strip() not in optional_subjects:
                        invalid_values.append(str(index + 2))
                elif not pd.isna(value) and str(value).strip():
                    invalid_values.append(str(index + 2))
            if invalid_values:
                errors.append(
                    (
                        "choose an optional subject for each student in row {}"
                        if optional_subjects
                        else "optional subject is not configured in row {}"
                    ).format(", ".join(invalid_values))
                )
        if errors:
            response.append("Names: " + "; ".join(errors))
        else:
            response.append("All data is present in Names")
        if (
            "Roll" in names.columns
            and not names["Roll"].isna().any()
            and _rolls_are_valid(names["Roll"])
        ):
            expected_rolls = {_roll_key(value) for value in names["Roll"]}
            for subject, frame in subject_frames.items():
                if (
                    "Roll" in frame.columns
                    and not frame["Roll"].isna().any()
                    and _rolls_are_valid(frame["Roll"])
                ):
                    actual_rolls = {_roll_key(value) for value in frame["Roll"]}
                    if actual_rolls != expected_rolls:
                        response.append("Rolls do not match in " + subject)
    return response
