import math
from pathlib import Path
from typing import Dict, List

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter, FilterColumn
from openpyxl.worksheet.table import Table, TableStyleInfo

from config import (
    canonical_subject_name,
    get_component_full_mark,
    is_no_gpa_subject,
    load_subject_map,
    load_subject_workbook_names,
    read_config,
)
from excel_store import DATA_DIR, read_workbooks
from grades import (
    calculate_gpa,
    grade_name,
    grade_point,
    optional_subject_mark,
)
from pdf_reports import WordPdfConverter, generate_mark_sheet
from ranking import merit_positions


def load_subject_codes(class_name: str) -> Dict[str, str]:
    return load_subject_map(class_name)


def load_calculation_summary(result_sheet_path: Path) -> Dict[str, object]:
    result_frame = pd.read_excel(result_sheet_path, header=None)
    if result_frame.empty:
        raise ValueError("The saved result sheet is empty.")

    required_columns = ("Roll", "Name", "Total", "GPA", "Position")
    header_row_index = next(
        (
            row_index
            for row_index in range(min(len(result_frame), 3))
            if set(required_columns).issubset({
                str(value).strip()
                for value in result_frame.iloc[row_index].tolist()
                if not pd.isna(value)
            })
        ),
        0,
    )

    column_indexes = {
        str(value).strip(): index
        for index, value in enumerate(result_frame.iloc[header_row_index].tolist())
    }
    missing_columns = [
        column for column in required_columns if column not in column_indexes
    ]
    if missing_columns:
        raise ValueError(
            "The saved result sheet is missing columns: {}".format(
                ", ".join(missing_columns)
            )
        )

    students = []
    positions = {}
    for row_index, row in result_frame.iloc[header_row_index + 1:].iterrows():
        roll_value = row.iloc[column_indexes["Roll"]]
        if pd.isna(roll_value):
            continue
        try:
            roll_number = float(roll_value)
            total_marks = float(row.iloc[column_indexes["Total"]])
            gpa = float(row.iloc[column_indexes["GPA"]])
            position_number = float(row.iloc[column_indexes["Position"]])
        except (TypeError, ValueError) as error:
            raise ValueError(
                "The saved result sheet has invalid data in row {}.".format(
                    row_index + 1
                )
            ) from error
        if (
            not all(math.isfinite(value) for value in (
                roll_number,
                total_marks,
                gpa,
                position_number,
            ))
            or not roll_number.is_integer()
            or not position_number.is_integer()
        ):
            raise ValueError(
                "The saved result sheet has invalid data in row {}.".format(
                    row_index + 1
                )
            )

        roll = int(roll_number)
        position = int(position_number)
        if roll in positions:
            raise ValueError(
                "The saved result sheet contains duplicate roll {}.".format(roll)
            )
        name_value = row.iloc[column_indexes["Name"]]
        name = "" if pd.isna(name_value) else str(name_value)
        student = {
            "position": position,
            "roll": roll,
            "name": name,
            "gpa": gpa,
            "total_marks": (
                int(total_marks) if total_marks.is_integer() else total_marks
            ),
        }
        positions[roll] = position
        students.append(student)

    ranked_students = sorted(
        students,
        key=lambda student: (student["position"], student["roll"]),
    )
    grade_distribution = {}
    for student in students:
        grade = grade_name(student["gpa"])
        grade_distribution[grade] = grade_distribution.get(grade, 0) + 1

    gpa_values = [student["gpa"] for student in students]
    passed = sum(gpa > 0 for gpa in gpa_values)
    failed = len(gpa_values) - passed
    first_student = ranked_students[0] if ranked_students else None
    return {
        "passed": passed,
        "failed": failed,
        "pass_percentage": round(passed * 100 / len(gpa_values), 2) if gpa_values else 0,
        "grade_distribution": grade_distribution,
        "top_students": ranked_students[:3],
        "first_name": first_student["name"] if first_student else "",
        "first_roll": first_student["roll"] if first_student else None,
        "first_gpa": first_student["gpa"] if first_student else 0,
        "gpa_five_count": sum(gpa == 5.00 for gpa in gpa_values),
        "positions": positions,
    }


def calculate_results(
    settings=None,
    generate_pdfs=True,
    data_dir=DATA_DIR,
    output_dir=Path("."),
    mark_sheet_dir=None,
    progress_callback=None,
) -> Dict[str, object]:
    settings = settings or read_config()
    subjects = settings["_Subjects"]
    mark_groups = settings["_Excel"]
    totals = [float(value) for value in settings["_Totals"]]
    optional_subjects = settings.get("_OptionalSubjects", subjects)
    subject_display_names = load_subject_workbook_names(
        settings["Class"],
        settings.get("Group"),
    )
    frames = read_workbooks(
        data_dir=data_dir,
        subjects=subjects,
        workbook_names=subject_display_names,
    )
    names = frames["names"]

    if "Name" not in names.columns:
        raise ValueError("names.xlsx must contain a Name column")
    if "Roll" not in names.columns:
        raise ValueError("names.xlsx must contain a Roll column")

    configured_count = int(settings["_StudentCount"])
    if len(names) != configured_count:
        raise ValueError(
            "names.xlsx contains {} rows; configured student count is {}".format(
                len(names), configured_count
            )
        )

    code_to_subject = load_subject_codes(settings["Class"])
    fourth_subject_column = next(
        (
            column
            for column in ("4th Subject", "Optional")
            if column in names.columns
        ),
        None,
    )
    subject_rows = {}
    for subject in subjects:
        frame = frames[subject]
        if "Roll" not in frame.columns:
            raise ValueError("{}.xlsx must contain a Roll column".format(subject))
        rows_by_roll = {}
        for _, subject_row in frame.iterrows():
            try:
                numeric_roll = float(subject_row["Roll"])
            except (TypeError, ValueError):
                raise ValueError("Invalid roll in {}.xlsx".format(subject))
            if not math.isfinite(numeric_roll) or not numeric_roll.is_integer():
                raise ValueError("Invalid roll in {}.xlsx".format(subject))
            roll = int(numeric_roll)
            if roll in rows_by_roll:
                raise ValueError("Duplicate roll {} in {}.xlsx".format(roll, subject))
            rows_by_roll[roll] = subject_row
        subject_rows[subject] = rows_by_roll

    academic_headers = []
    continuous_headers = []
    for subject, column_string in zip(subjects, mark_groups):
        header_subject = subject_display_names.get(
            subject,
            canonical_subject_name(subject),
        )
        if is_no_gpa_subject(subject):
            continuous_headers.append(header_subject)
            continue
        academic_headers.append(header_subject)
    output_headers = ["Roll", "Name"] + academic_headers + continuous_headers
    output_headers.extend(["Total", "GPA", "Position", "Pass/Fail"])
    output_rows = [output_headers]
    ranking_rows = []
    student_details = []
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)
    pdf_output_dir = Path(mark_sheet_dir) if mark_sheet_dir else output_path / "mark_sheets"
    seen_rolls = set()

    for row_index in range(configured_count):
        try:
            numeric_roll = float(names.loc[row_index, "Roll"])
        except (TypeError, ValueError):
            raise ValueError("Invalid student roll in names.xlsx row {}".format(row_index + 2))
        if not math.isfinite(numeric_roll) or not numeric_roll.is_integer():
            raise ValueError("Invalid student roll in names.xlsx row {}".format(row_index + 2))
        roll = int(numeric_roll)
        if roll in seen_rolls:
            raise ValueError("Duplicate roll {} in names.xlsx".format(roll))
        seen_rolls.add(roll)
        name = names.loc[row_index, "Name"]
        if pd.isna(name) or not str(name).strip():
            raise ValueError("Name is missing for roll {}".format(roll))

        subject_gps = []
        subject_marks = []
        subject_output = []
        continuous_output = []
        display_marks = []
        display_gps = []
        gpa_marks = []
        component_details = {}
        optional_code = (
            names.loc[row_index, fourth_subject_column]
            if fourth_subject_column is not None
            else None
        )
        optional_subject = None
        if not pd.isna(optional_code):
            optional_value = str(optional_code).strip()
            try:
                optional_subject = subjects[subjects.index(optional_value)]
            except (TypeError, ValueError):
                try:
                    optional_subject = code_to_subject.get(str(int(optional_code)))
                except (TypeError, ValueError):
                    optional_subject = None
        if optional_subject is None and optional_subjects:
            raise ValueError("4th subject is missing or invalid for roll {}".format(roll))
        if optional_subject is not None and optional_subject not in optional_subjects:
            raise ValueError(
                "{} is not configured as a 4th subject for roll {}".format(
                    optional_subject, roll
                )
            )

        optional_index = subjects.index(optional_subject) if optional_subject in subjects else None
        gpa_optional_index = None

        for subject, column_string, total in zip(subjects, mark_groups, totals):
            frame = frames[subject]
            if len(frame) != configured_count:
                raise ValueError(
                    "{}.xlsx contains {} rows; expected exactly {}".format(
                        subject, len(frame), configured_count
                    )
                )

            mark_row = subject_rows[subject].get(roll)
            if mark_row is None:
                raise ValueError("Missing roll {} in {}.xlsx".format(roll, subject))
            columns = [column.strip() for column in column_string.split(",") if column.strip()]
            missing_columns = [column for column in columns if column not in frame.columns]
            if missing_columns:
                raise ValueError(
                    "{}.xlsx is missing columns: {}".format(
                        subject, ", ".join(missing_columns)
                    )
                )

            marks = []
            component_pass_failed = False
            for column in columns:
                value = mark_row[column]
                if pd.isna(value):
                    raise ValueError(
                        "Missing mark for roll {} in {} ({})".format(roll, subject, column)
                    )
                try:
                    numeric_mark = float(value)
                except (TypeError, ValueError):
                    raise ValueError(
                        "Invalid mark for roll {} in {} ({})".format(roll, subject, column)
                    )
                if numeric_mark < 0:
                    raise ValueError(
                        "Negative mark for roll {} in {} ({})".format(roll, subject, column)
                    )
                component_full_mark = get_component_full_mark(
                    settings["Class"],
                    subject,
                    column,
                )
                normalized_column = column.casefold()
                is_pass_required_component = any(
                    component in normalized_column
                    for component in ("mcq", "cq", "written", "practical")
                )
                if (
                    settings.get("_RequireIndividualComponentPass", False)
                    and is_pass_required_component
                    and component_full_mark > 0
                    and numeric_mark < round(component_full_mark / 3)
                ):
                    component_pass_failed = True
                if component_full_mark > 0 and numeric_mark > component_full_mark:
                    raise ValueError(
                        "Marks exceed the full mark of {} for {} ({})".format(
                            component_full_mark,
                            subject,
                            column,
                        )
                    )
                marks.append(numeric_mark)
            if sum(marks) > total:
                raise ValueError(
                    "Marks exceed the total of {} for roll {} in {}".format(
                        total, roll, subject
                    )
                )

            component_details[subject] = list(zip(columns, marks))
            display_marks.append(sum(marks))
            if is_no_gpa_subject(subject):
                display_gps.append("")
                continuous_output.append(sum(marks))
                continue

            calculated_mark = sum(marks)
            if subject == optional_subject:
                calculated_mark = optional_subject_mark(calculated_mark)
            subject_marks.append(calculated_mark)
            gpa_marks.append(calculated_mark)
            subject_gp = (
                0.0
                if component_pass_failed
                else grade_point(marks, total)
            )
            subject_gps.append(subject_gp)
            if subject == optional_subject:
                gpa_optional_index = len(subject_gps) - 1
            display_gps.append(grade_name(subject_gp))
            subject_output.append(sum(marks))

        gpa = calculate_gpa(subject_gps, gpa_optional_index)
        ranking_rows.append((roll, gpa, sum(gpa_marks)))
        student_details.append({
            "roll": roll,
            "name": str(name),
            "marks": display_marks,
            "gps": display_gps,
            "gpa_marks": gpa_marks,
            "total_marks": sum(subject_marks),
            "components": component_details,
            "gpa": gpa,
            "optional": optional_subject,
        })
        output_rows.append([
            roll,
            str(name).title(),
        ] + subject_output + continuous_output + [
            sum(subject_marks),
            "{:.2f}".format(gpa),
        ])
        if progress_callback is not None:
            progress_callback(
                row_index + 1,
                configured_count,
                "calculation",
            )

    positions = merit_positions(ranking_rows)
    for row, detail in zip(output_rows[1:], student_details):
        row.append(positions[detail["roll"]])
        row.append("Pass" if detail["gpa"] > 0 else "Fail")

    result_frame = pd.DataFrame(output_rows)
    result_sheet_path = output_path / "result_sheet.xlsx"
    result_frame.to_excel(result_sheet_path, index=False, header=False)
    workbook = load_workbook(result_sheet_path)
    worksheet = workbook.active

    caption_parts = [
        settings.get("School", "").strip(),
        settings.get("Exam", "").strip(),
        "Class {}".format(settings["Class"]),
    ]
    if settings.get("Group"):
        caption_parts.append(settings["Group"])
    if settings.get("Shift"):
        caption_parts.append(settings["Shift"])
    if settings.get("Section"):
        caption_parts.append("Section {}".format(settings["Section"]))
    caption = " | ".join(part for part in caption_parts if part)

    worksheet.insert_rows(1)
    worksheet["A1"] = caption
    worksheet.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=worksheet.max_column,
    )
    worksheet.freeze_panes = "A3"
    worksheet.print_title_rows = "1:2"
    worksheet.page_setup.orientation = worksheet.ORIENTATION_LANDSCAPE
    worksheet.page_setup.paperSize = worksheet.PAPERSIZE_A4
    worksheet.page_setup.fitToWidth = 1
    worksheet.page_setup.fitToHeight = 0
    worksheet.sheet_properties.pageSetUpPr.fitToPage = True
    worksheet.page_margins.left = 0.25
    worksheet.page_margins.right = 0.25
    worksheet.page_margins.top = 0.75
    worksheet.page_margins.bottom = 0.5

    cell_border = Border(
        left=Side(style="thin", color="B7C9D6"),
        right=Side(style="thin", color="B7C9D6"),
        top=Side(style="thin", color="B7C9D6"),
        bottom=Side(style="thin", color="B7C9D6"),
    )
    for cell in worksheet[1]:
        cell.font = Font(name="Arial Narrow", bold=True, size=14)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    for cell in worksheet[2]:
        cell.font = Font(name="Arial Narrow", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border

    for row in worksheet.iter_rows(min_row=3, max_row=worksheet.max_row):
        for cell in row:
            cell.font = Font(name="Arial Narrow", size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = cell_border

    worksheet.row_dimensions[1].height = 30
    worksheet.row_dimensions[2].height = 42

    for column_index in range(1, worksheet.max_column + 1):
        column_letter = get_column_letter(column_index)
        values = [
            str(worksheet.cell(row=row_index, column=column_index).value or "")
            for row_index in range(2, worksheet.max_row + 1)
        ]
        content_width = max((len(value) for value in values), default=0)
        if column_index == 1:
            width = max(7, min(9, content_width + 1))
        elif column_index == 2:
            width = max(12, min(18, content_width + 2))
        else:
            width = max(7, min(12, content_width + 1))
        worksheet.column_dimensions[column_letter].width = width

    table_ref = "A2:{}{}".format(
        get_column_letter(worksheet.max_column),
        worksheet.max_row,
    )
    result_table = Table(displayName="ResultTable", ref=table_ref)
    result_table.autoFilter = AutoFilter(
        ref=table_ref,
        filterColumn=[
            FilterColumn(colId=column_index, showButton=True)
            for column_index in range(worksheet.max_column)
        ],
    )
    result_table.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight1",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=False,
        showColumnStripes=False,
    )
    worksheet.add_table(result_table)

    workbook.save(result_sheet_path)

    if generate_pdfs:
        if progress_callback is not None:
            progress_callback(0, configured_count, "mark_sheet")
        with WordPdfConverter() as converter:
            for index, detail in enumerate(student_details, 1):
                generate_mark_sheet(
                    roll=detail["roll"],
                    name=detail["name"],
                    section=settings["Section"],
                    school=settings["School"],
                    school_address=settings.get("School Address", ""),
                    exam=settings["Exam"],
                    class_name=settings.get("Class", ""),
                    shift=settings.get("Shift", ""),
                    group=settings.get("Group", ""),
                    subjects=subjects,
                    marks=detail["marks"],
                    components=detail["components"],
                    gps=detail["gps"],
                    gpa=detail["gpa"],
                    position=positions[detail["roll"]],
                    total_marks=detail["total_marks"],
                    optional_subject=detail["optional"],
                    output_dir=pdf_output_dir,
                    converter=converter,
                    subject_display_names=subject_display_names,
                )
                if progress_callback is not None:
                    progress_callback(index, configured_count, "mark_sheet")

    if progress_callback is not None:
        progress_callback(configured_count, configured_count, "complete")

    gpa_values = [detail["gpa"] for detail in student_details]
    grade_distribution = {}
    for gpa in gpa_values:
        grade = grade_name(gpa)
        grade_distribution[grade] = grade_distribution.get(grade, 0) + 1
    pass_count = sum(gpa > 0 for gpa in gpa_values)
    fail_count = len(gpa_values) - pass_count
    ranked_students = sorted(
        student_details,
        key=lambda item: positions[item["roll"]],
    )
    first_detail = ranked_students[0] if ranked_students else None
    top_students = [
        {
            "position": positions[detail["roll"]],
            "roll": detail["roll"],
            "name": detail["name"],
            "gpa": detail["gpa"],
            "total_marks": detail["total_marks"],
        }
        for detail in ranked_students[:3]
    ]

    return {
        "passed": pass_count,
        "failed": fail_count,
        "pass_percentage": round(pass_count * 100 / len(gpa_values), 2) if gpa_values else 0,
        "grade_distribution": grade_distribution,
        "top_students": top_students,
        "first_name": first_detail["name"] if first_detail else "",
        "first_roll": first_detail["roll"] if first_detail else None,
        "first_gpa": first_detail["gpa"] if first_detail else 0,
        "gpa_five_count": sum(gpa == 5.00 for gpa in gpa_values),
        "positions": positions,
    }
