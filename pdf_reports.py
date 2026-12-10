import sys
from pathlib import Path

from docx import Document
from docx.enum.table import (
    WD_CELL_VERTICAL_ALIGNMENT,
    WD_ROW_HEIGHT_RULE,
    WD_TABLE_ALIGNMENT,
)
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt

from config import canonical_subject_name, is_no_gpa_subject, load_mark_distribution
from grades import grade_name, grade_point


_SUBJECT_COLUMN_WIDTHS = [
    2.516, 0.566, 0.564, 0.493, 0.518,
    0.648, 0.471, 0.613, 0.446, 0.435,
]
_TABLE_GAP = Pt(10)
_GRADE_POINTS = {
    "A+": 5.0,
    "A": 4.0,
    "A-": 3.5,
    "B": 3.0,
    "C": 2.0,
    "D": 1.0,
    "F": 0.0,
}
_CLASS_NAMES = {
    "6": "SIX",
    "7": "SEVEN",
    "8": "EIGHT",
    "9": "NINE",
    "10": "TEN",
}


def letter_grade_to_gp(letter_grade):
    value = _GRADE_POINTS.get(str(letter_grade).strip())
    return "" if value is None else _format_number(value)


def _format_number(value):
    if value is None or value == "":
        return ""
    number = float(value)
    if number.is_integer():
        return str(int(number))
    return "{:.2f}".format(number).rstrip("0").rstrip(".")


def _format_gpa(value):
    if value is None or value == "":
        return ""
    return "{:.2f}".format(float(value))


def _display_subject(subject, subject_display_names=None):
    value = (subject_display_names or {}).get(subject)
    if value is None:
        value = canonical_subject_name(subject)
        return value.upper()
    if canonical_subject_name(value) == "Religion":
        return "RELIGION"
    return value.upper()


def _display_optional_subject(subject, subject_display_names=None):
    return _display_subject(subject or "", subject_display_names)


def _set_cell_shading(cell, fill):
    properties = cell._tc.get_or_add_tcPr()
    shading = properties.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        properties.append(shading)
    shading.set(qn("w:fill"), fill)


def _set_cell_margins(cell, value=45, **edge_values):
    properties = cell._tc.get_or_add_tcPr()
    margins = properties.first_child_found_in("w:tcMar")
    if margins is None:
        margins = OxmlElement("w:tcMar")
        properties.append(margins)
    for edge in ("top", "left", "bottom", "right"):
        element = margins.find(qn("w:" + edge))
        if element is None:
            element = OxmlElement("w:" + edge)
            margins.append(element)
        element.set(qn("w:w"), str(edge_values.get(edge, value)))
        element.set(qn("w:type"), "dxa")


def _set_table_borders(table, visible=True):
    properties = table._tbl.tblPr
    borders = properties.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        properties.append(borders)

    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = borders.find(qn("w:" + edge))
        if element is None:
            element = OxmlElement("w:" + edge)
            borders.append(element)
        element.set(qn("w:val"), "single" if visible else "nil")
        if visible:
            element.set(qn("w:sz"), "4")
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "000000")


def _set_cell_border(cell, edge, visible=True):
    properties = cell._tc.get_or_add_tcPr()
    borders = properties.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        properties.append(borders)
    element = borders.find(qn("w:" + edge))
    if element is None:
        element = OxmlElement("w:" + edge)
        borders.append(element)
    element.set(qn("w:val"), "single" if visible else "nil")
    if visible:
        element.set(qn("w:sz"), "6")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "000000")


def _set_cell_text(
    cell,
    value,
    *,
    bold=False,
    size=8.0,
    align=WD_ALIGN_PARAGRAPH.CENTER,
    fill=None,
):
    cell.text = ""
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    if fill:
        _set_cell_shading(cell, fill)

    paragraph = cell.paragraphs[0]
    paragraph.alignment = align
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.05
    run = paragraph.add_run(str(value) if value is not None else "")
    run.font.name = "Tahoma"
    run.font.size = Pt(size)
    run.bold = bold


def _configure_table(table, widths, cell_margins=45):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = "Normal Table"
    _set_table_borders(table)
    for index, width in enumerate(widths):
        table.columns[index].width = Inches(width)
    for row in table.rows:
        for index, cell in enumerate(row.cells):
            cell.width = Inches(widths[index])
            if isinstance(cell_margins, dict):
                _set_cell_margins(cell, **cell_margins)
            else:
                _set_cell_margins(cell, value=cell_margins)


def _add_table_spacer(document):
    spacer = document.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = _TABLE_GAP


def _component_full_mark(distribution, subject, component_name):
    entry = distribution.get(subject, {})
    normalized_component = str(component_name).strip().casefold()
    normalized_subject = str(subject).strip().casefold()

    if normalized_subject in {"bangla", "english"}:
        first_paper = normalized_component.startswith(
            ("1st paper ", "first paper ")
        )
        paper_key = "1st" if first_paper else "2nd"
        paper_components = entry.get("papers", {}).get(paper_key, {})
        if "mcq" in normalized_component:
            return float(paper_components.get("MCQ", 0.0))
        if "cq" in normalized_component or "written" in normalized_component:
            return float(paper_components.get("Written", 0.0))

    components = entry.get("components", {})
    if "mcq" in normalized_component:
        return float(components.get("MCQ", 0.0))
    if "written" in normalized_component or "cq" in normalized_component:
        return float(components.get("Written", 0.0))
    if "practical" in normalized_component:
        return float(components.get("Practical", 0.0))
    if normalized_component == "ca":
        return float(components.get("CA", 0.0))
    return 0.0


def _component_label(component_name):
    normalized = str(component_name).strip().casefold()
    if "mcq" in normalized:
        return "MCQ"
    if "practical" in normalized:
        return "PRAC"
    if "cq" in normalized or "written" in normalized:
        return "CRE"
    return "CRE"


def _component_marks(subject_components):
    values = {}
    for component_name, component_mark in subject_components:
        label = _component_label(component_name)
        values[label] = values.get(label, 0.0) + component_mark
    return values


def _paper_key(component_name):
    normalized = str(component_name).strip().casefold()
    if normalized.startswith(("1st paper ", "first paper ")):
        return "1st"
    if normalized.startswith(("2nd paper ", "second paper ")):
        return "2nd"
    return None


def _row_values(
    subject,
    subject_components,
    grade,
    distribution,
    no_gpa=False,
    subject_label=None,
    subject_display_names=None,
):
    subject_total = sum(mark for _name, mark in subject_components)
    full_mark = sum(
        _component_full_mark(distribution, subject, name)
        for name, _mark in subject_components
    )
    if full_mark <= 0:
        full_mark = subject_total

    if no_gpa:
        if full_mark > 0:
            grade = grade_name(grade_point([subject_total], full_mark))
        else:
            grade = ""
        return [
            _display_subject(subject_label or subject, subject_display_names),
            _format_number(full_mark),
            "",
            "",
            "",
            "",
            _format_number(subject_total),
            _format_number(subject_total),
            grade,
            letter_grade_to_gp(grade),
        ]

    component_values = _component_marks(subject_components)
    if subject_label:
        return [
            _display_subject(subject_label, subject_display_names),
            _format_number(full_mark),
            "",
            "",
            "",
            "",
            "",
            _format_number(subject_total),
            grade,
            letter_grade_to_gp(grade),
        ]

    return [
        _display_subject(subject_label or subject, subject_display_names),
        _format_number(full_mark),
        _format_number(component_values.get("CRE")),
        _format_number(component_values.get("MCQ")),
        _format_number(component_values.get("PRAC")),
        _format_number(subject_total),
        "",
        _format_number(subject_total),
        grade,
        letter_grade_to_gp(grade),
    ]


def _append_mark_row(table, values, bold=False, fill=None):
    row = table.add_row()
    for index, (cell, value) in enumerate(zip(row.cells, values)):
        cell.width = Inches(_SUBJECT_COLUMN_WIDTHS[index])
        _set_cell_margins(
            cell,
            top=35,
            left=30,
            bottom=35,
            right=30,
        )
        if index == 0:
            alignment = (
                WD_ALIGN_PARAGRAPH.RIGHT
                if str(value).endswith(" TOTAL :")
                else WD_ALIGN_PARAGRAPH.LEFT
            )
        else:
            alignment = WD_ALIGN_PARAGRAPH.CENTER
        _set_cell_text(
            cell,
            value,
            bold=bold,
            size=8,
            align=alignment,
            fill=fill,
        )


def _append_summary_row(table, label, value="", right_label="", right_value=""):
    row = table.add_row()
    cells = row.cells
    for cell in cells:
        _set_cell_margins(
            cell,
            top=35,
            left=30,
            bottom=35,
            right=30,
        )
    left_label = cells[0].merge(cells[4])
    _set_cell_text(left_label, label, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _set_cell_text(cells[5], value)
    if right_label:
        right_label_cell = cells[6].merge(cells[8])
        _set_cell_text(
            right_label_cell,
            right_label,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )
    else:
        for cell in cells[6:9]:
            _set_cell_text(cell, "")
    _set_cell_text(cells[9], right_value)


def _total_grade_points(subjects, gps, optional_subject):
    points = {}
    for subject, grade in zip(subjects, gps):
        if is_no_gpa_subject(subject):
            continue
        value = _GRADE_POINTS.get(str(grade).strip())
        if value is not None:
            points[subject] = value
    if optional_subject not in points:
        return sum(points.values())
    optional_bonus = max(points[optional_subject] - 2.0, 0.0)
    return sum(
        value for subject, value in points.items()
        if subject != optional_subject
    ) + optional_bonus


def create_mark_sheet_docx(
    roll,
    name,
    section,
    school,
    exam,
    subjects,
    marks,
    gps,
    gpa,
    position,
    total_marks=None,
    class_name="",
    shift="",
    output_dir=Path("mark_sheets"),
    components=None,
    optional_subject=None,
    group="",
    school_address="",
    subject_display_names=None,
):
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)
    destination = output_path / "Mark_Sheet_Roll{}.docx".format(roll)

    document = Document()
    page = document.sections[0]
    page.page_width = Mm(210)
    page.page_height = Mm(297)
    page.top_margin = Inches(0.45)
    page.bottom_margin = Inches(0.45)
    page.footer_distance = Inches(0.15)
    page.left_margin = Inches(0.5)
    page.right_margin = Inches(0.5)
    header = document.add_table(rows=1, cols=3)
    _configure_table(header, [1.35, 4.32, 1.6], cell_margins=20)
    _set_table_borders(header, visible=False)
    _set_cell_margins(
        header.cell(0, 2),
        top=0,
        left=20,
        bottom=20,
        right=0,
    )
    grade_cell = header.cell(0, 2)
    grade_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    grade_anchor = grade_cell.paragraphs[0]
    grade_anchor.paragraph_format.space_before = Pt(0)
    grade_anchor.paragraph_format.space_after = Pt(0)
    grade_anchor.paragraph_format.line_spacing = Pt(1)
    title_cell = header.cell(0, 1)
    title_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    title_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    title_cell.text = ""
    title_paragraph = title_cell.paragraphs[0]
    title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_paragraph.paragraph_format.space_after = Pt(0)
    title_run = title_paragraph.add_run(str(school).upper())
    title_run.font.name = "Tahoma"
    title_run.font.size = Pt(15)
    address = str(school_address).strip()
    if address:
        address_run = title_paragraph.add_run("\n" + address.upper())
        address_run.font.name = "Tahoma"
        address_run.font.size = Pt(10)

    caption = title_cell.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption.paragraph_format.space_before = Pt(40)
    caption.paragraph_format.space_after = Pt(0)
    caption.paragraph_format.line_spacing = Pt(14)
    caption_run = caption.add_run("ACADEMIC TRANSCRIPT")
    caption_run.font.name = "Tahoma"
    caption_run.font.size = Pt(12)
    caption_run.underline = True

    photo_cell = header.cell(0, 0)
    photo_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    _set_cell_margins(
        photo_cell,
        top=0,
        left=20,
        bottom=20,
        right=20,
    )
    photo_table = photo_cell.add_table(rows=1, cols=1)
    photo_cell._tc.remove(photo_cell.paragraphs[0]._p)
    _configure_table(photo_table, [1.05], cell_margins=20)
    photo_table.rows[0].height = Inches(1.05)
    photo_table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    _set_cell_text(photo_table.cell(0, 0), "STUDENT\nPHOTO", size=7)

    grade_rows = [
        ("GRADE", "MARKS(%)", "GP"),
        ("A+", "80-100", "5"),
        ("A", "70-79", "4"),
        ("A-", "60-69", "3.5"),
        ("B", "50-59", "3"),
        ("C", "40-49", "2"),
        ("D", "33-39", "1"),
        ("F", "0-32", "0"),
    ]
    grade_table = header.cell(0, 2).add_table(rows=len(grade_rows), cols=3)
    _configure_table(grade_table, [0.45, 0.72, 0.38], cell_margins=20)
    grade_table.alignment = WD_TABLE_ALIGNMENT.RIGHT
    for row_index, values in enumerate(grade_rows):
        for column_index, value in enumerate(values):
            _set_cell_text(
                grade_table.cell(row_index, column_index),
                value,
                bold=row_index == 0,
                size=6.5,
                fill="E2E6EC" if row_index == 0 else None,
            )

    _add_table_spacer(document)

    details = document.add_table(rows=3, cols=6)
    _configure_table(
        details,
        [1.25, 1.75, 1.1, 1.15, 0.85, 1.17],
        cell_margins={"top": 32, "left": 55, "bottom": 32, "right": 55},
    )
    details.cell(0, 1).merge(details.cell(0, 3))
    details.cell(2, 3).merge(details.cell(2, 5))
    class_label = "{}-{}-{}".format(
        _CLASS_NAMES.get(str(class_name).strip(), str(class_name).upper()),
        str(shift).upper(),
        str(section).upper(),
    ).strip("-")
    detail_rows = [
        ["STUDENT'S NAME", str(name).upper(), "CLASS", class_label],
        ["STUDENT ID", "", "EXAMINATION", str(exam).upper(), "ROLL NO", roll],
        [
            "GROUP",
            str(group).upper(),
            "4TH PAPER",
            _display_optional_subject(optional_subject, subject_display_names),
        ],
    ]
    for row_index, values in enumerate(detail_rows):
        row_cells = details.rows[row_index].cells
        if row_index == 0:
            row_values = [values[0], values[1], values[2], values[3]]
            target_cells = [row_cells[0], row_cells[1], row_cells[4], row_cells[5]]
        elif row_index == 1:
            row_values = values
            target_cells = row_cells
        else:
            row_values = values
            target_cells = [row_cells[0], row_cells[1], row_cells[2], row_cells[3]]
        for index, (cell, value) in enumerate(zip(target_cells, row_values)):
            is_label = index % 2 == 0
            _set_cell_text(
                cell,
                value,
                size=8.5,
                align=WD_ALIGN_PARAGRAPH.LEFT,
                fill="F0F2F5" if is_label else None,
            )

    _add_table_spacer(document)

    mark_table = document.add_table(rows=1, cols=10)
    _configure_table(
        mark_table,
        _SUBJECT_COLUMN_WIDTHS,
        cell_margins={"top": 35, "left": 30, "bottom": 35, "right": 30},
    )
    mark_table.autofit = False
    headings = [
        "SUBJECT",
        "FULL\nMARK",
        "WRITTEN",
        "MCQ",
        "PRAC",
        "SUB\nTOTAL",
        "CA",
        "TOTAL",
        "LG",
        "GP",
    ]
    for index, (cell, heading) in enumerate(zip(mark_table.rows[0].cells, headings)):
        cell.width = Inches(_SUBJECT_COLUMN_WIDTHS[index])
        _set_cell_text(cell, heading, size=8, fill="E2E6EC")

    components = components or {}
    distribution = load_mark_distribution(class_name)
    grades_by_subject = dict(zip(subjects, gps))
    academic_subjects = [
        subject for subject in subjects
        if not is_no_gpa_subject(subject)
    ]
    continuous_subjects = [
        subject for subject in subjects
        if is_no_gpa_subject(subject)
    ]

    for subject in academic_subjects:
        subject_components = components.get(subject, [])
        if subject.strip().casefold() in {"bangla", "english"}:
            papers = {"1st": [], "2nd": []}
            for component_name, component_mark in subject_components:
                paper = _paper_key(component_name)
                if paper:
                    papers[paper].append((component_name, component_mark))
            for paper in ("1st", "2nd"):
                paper_components = papers[paper]
                if not paper_components:
                    continue
                paper_values = _component_marks(paper_components)
                paper_total = sum(paper_values.values())
                paper_full_mark = sum(
                    _component_full_mark(distribution, subject, component_name)
                    for component_name, _mark in paper_components
                )
                if paper_full_mark <= 0:
                    paper_full_mark = paper_total
                _append_mark_row(
                    mark_table,
                    [
                        "{} {} PAPER".format(
                            _display_subject(subject, subject_display_names),
                            paper.upper(),
                        ),
                        _format_number(paper_full_mark),
                        _format_number(paper_values.get("CRE")),
                        _format_number(paper_values.get("MCQ")),
                        _format_number(paper_values.get("PRAC")),
                        _format_number(paper_total),
                        "",
                        "",
                        "",
                        "",
                    ],
                )

            if any(papers.values()):
                _append_mark_row(
                    mark_table,
                    _row_values(
                        subject,
                        subject_components,
                        grades_by_subject.get(subject, ""),
                        distribution,
                        subject_label="{} TOTAL :".format(
                            _display_subject(subject, subject_display_names)
                        ),
                        subject_display_names=subject_display_names,
                    ),
                    fill="F2F4F8",
                )
                continue

        _append_mark_row(
            mark_table,
            _row_values(
                subject,
                subject_components,
                grades_by_subject.get(subject, ""),
                distribution,
                subject_display_names=subject_display_names,
            ),
        )

    total_points = _total_grade_points(subjects, gps, optional_subject)
    _append_summary_row(
        mark_table,
        "TOTAL MARKS :",
        _format_number(sum(marks) if total_marks is None else total_marks),
        "TOTAL GP :",
        _format_number(total_points),
    )
    _append_summary_row(
        mark_table,
        "GPA :",
        _format_gpa(gpa),
    )
    _append_summary_row(
        mark_table,
        "POSITION IN SEC:",
        position,
    )
    _append_summary_row(mark_table, "POSITION IN SHIFT:")
    _append_summary_row(mark_table, "POSITION IN CLASS:")
    
    for subject in continuous_subjects:
        _append_mark_row(
            mark_table,
            _row_values(
                subject,
                components.get(subject, []),
                "",
                distribution,
                no_gpa=True,
                subject_display_names=subject_display_names,
            ),
        )

    _add_table_spacer(document)

    remarks = document.add_table(rows=2, cols=8)
    _configure_table(
        remarks,
        [1.45, 0.36, 1.45, 0.36, 1.45, 0.36, 1.48, 0.36],
        cell_margins={"top": 40, "left": 20, "bottom": 20, "right": 20},
    )
    remarks.cell(0, 0).merge(remarks.cell(0, 7))
    _set_cell_text(remarks.cell(0, 0), "REMARKS", bold=True, fill="E2E6EC")
    for index, label in enumerate(
        ("GOOD", "", "SATISFACTORY", "", "POOR", "", "FAIL", "")
    ):
        _set_cell_text(remarks.cell(1, index), label, size=8)

    _add_table_spacer(document)

    activities = document.add_table(rows=1, cols=3)
    _configure_table(activities, [3.55, 0.17, 3.55], cell_margins=0)
    _set_table_borders(activities, visible=False)
    behavior_table = activities.cell(0, 0).add_table(rows=3, cols=4)
    _configure_table(
        behavior_table,
        [1.45, 0.32, 1.46, 0.32],
        cell_margins={"top": 28, "left": 45, "bottom": 28, "right": 45},
    )
    behavior_table.cell(0, 0).merge(behavior_table.cell(0, 3))
    _set_cell_text(
        behavior_table.cell(0, 0),
        "STUDENT'S BEHAVIOUR",
        bold=True,
        size=8,
        fill="E2E6EC",
    )
    behavior_options = [
        ("VERY GOOD", "", "GOOD", ""),
        ("NOT SATISFACTORY", "", "IMPROVEMENT NEEDED", ""),
    ]
    for row_index, values in enumerate(behavior_options, 1):
        for column_index, value in enumerate(values):
            _set_cell_text(
                behavior_table.cell(row_index, column_index),
                value,
                size=8,
            )

    activities_table = activities.cell(0, 2).add_table(rows=3, cols=4)
    _configure_table(
        activities_table,
        [1.45, 0.32, 1.46, 0.32],
        cell_margins={"top": 28, "left": 45, "bottom": 28, "right": 45},
    )
    activities_table.cell(0, 0).merge(activities_table.cell(0, 3))
    _set_cell_text(
        activities_table.cell(0, 0),
        "CO-CURRICULAR ACTIVITIES",
        bold=True,
        size=8,
        fill="E2E6EC",
    )
    activity_options = [
        ("CULTURAL ACTIVITIES", "", "SCOUTS/GIRLS GUIDE", ""),
        ("SPORTS", "", "RED CRESCENT", ""),
    ]
    for row_index, values in enumerate(activity_options, 1):
        for column_index, value in enumerate(values):
            _set_cell_text(
                activities_table.cell(row_index, column_index),
                value,
                size=8,
            )

    for cell in (activities.cell(0, 0), activities.cell(0, 2)):
        cell._tc.remove(cell.paragraphs[0]._p)
        for paragraph in cell.paragraphs:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = Pt(1)

    footer = page.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.paragraph_format.space_before = Pt(0)
    footer_paragraph.paragraph_format.space_after = Pt(0)
    footer_paragraph.paragraph_format.line_spacing = Pt(1)
    signatures = footer.add_table(rows=1, cols=3, width=Inches(7.27))
    _configure_table(
        signatures,
        [2.3, 2.67, 2.3],
        cell_margins={"top": 40, "left": 20, "bottom": 20, "right": 20},
    )
    _set_table_borders(signatures, visible=False)
    _set_cell_text(
        signatures.cell(0, 0),
        "CLASS TEACHER'S SIGNATURE",
        bold=True,
        size=8,
    )
    signatures.cell(0, 0).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
    _set_cell_border(signatures.cell(0, 0), "top")
    _set_cell_text(signatures.cell(0, 1), "")
    _set_cell_text(
        signatures.cell(0, 2),
        "HEADMASTER'S SIGNATURE",
        bold=True,
        size=8,
    )
    signatures.cell(0, 2).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
    _set_cell_border(signatures.cell(0, 2), "top")
    document.save(str(destination))
    return destination


class WordPdfConverter:
    def __init__(self):
        self.application = None

    def __enter__(self):
        if sys.platform != "win32":
            raise RuntimeError("Microsoft Word PDF conversion requires Windows.")
        try:
            from win32com.client import DispatchEx
        except ImportError as error:
            raise RuntimeError(
                "Microsoft Word PDF conversion requires pywin32."
            ) from error

        self.application = DispatchEx("Word.Application")
        try:
            self.application.Visible = False
            self.application.DisplayAlerts = 0
        except Exception:
            self.application.Quit()
            self.application = None
            raise
        return self

    def convert(self, docx_path, pdf_path):
        if self.application is None:
            raise RuntimeError("Microsoft Word converter is not open.")

        document = self.application.Documents.Open(
            FileName=str(Path(docx_path).resolve()),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
        )
        try:
            document.ExportAsFixedFormat(
                OutputFileName=str(Path(pdf_path).resolve()),
                ExportFormat=17,
                OpenAfterExport=False,
            )
        finally:
            document.Close(SaveChanges=0)

        output_path = Path(pdf_path)
        if not output_path.is_file() or output_path.stat().st_size == 0:
            raise RuntimeError(
                "Microsoft Word did not create a PDF for {}".format(docx_path)
            )
        return output_path

    def __exit__(self, _exception_type, _exception, _traceback):
        if self.application is not None:
            application = self.application
            self.application = None
            application.Quit()


def generate_mark_sheet(
    roll,
    name,
    section,
    school,
    exam,
    subjects,
    marks,
    gps,
    gpa,
    position,
    total_marks=None,
    class_name="",
    shift="",
    output_dir=Path("mark_sheets"),
    components=None,
    optional_subject=None,
    converter=None,
    group="",
    school_address="",
    subject_display_names=None,
):
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)
    docx_path = create_mark_sheet_docx(
        roll=roll,
        name=name,
        section=section,
        school=school,
        exam=exam,
        subjects=subjects,
        marks=marks,
        gps=gps,
        gpa=gpa,
        position=position,
        total_marks=total_marks,
        class_name=class_name,
        shift=shift,
        output_dir=output_path,
        components=components,
        optional_subject=optional_subject,
        group=group,
        school_address=school_address,
        subject_display_names=subject_display_names,
    )
    pdf_path = output_path / "Mark_Sheet_Roll{}.pdf".format(roll)
    pending_pdf = output_path / ".Mark_Sheet_Roll{}.pending.pdf".format(roll)

    def convert_and_finalize(active_converter):
        if pending_pdf.exists():
            pending_pdf.unlink()
        try:
            active_converter.convert(docx_path, pending_pdf)
            pending_pdf.replace(pdf_path)
        finally:
            if pending_pdf.exists():
                pending_pdf.unlink()
        return pdf_path

    if converter is not None:
        return convert_and_finalize(converter)
    with WordPdfConverter() as active_converter:
        return convert_and_finalize(active_converter)
