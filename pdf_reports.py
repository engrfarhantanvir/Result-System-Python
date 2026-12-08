from pathlib import Path

from fpdf import FPDF

from config import is_no_gpa_subject, load_mark_distribution
from grades import grade_name


def letter_grade_to_gp(letter_grade):
    return {
        "A+": "5.00",
        "A": "4.00",
        "A-": "3.50",
        "B": "3.00",
        "C": "2.00",
        "D": "1.00",
        "F": "0.00",
    }.get(str(letter_grade).strip(), "")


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
):
    output_path = Path(output_dir)
    output_path.mkdir(parents=True, exist_ok=True)

    pdf = FPDF(orientation="P")
    pdf.add_page()
    page_width = pdf.w - pdf.l_margin - pdf.r_margin

    pdf.set_font("Times", size=15)
    pdf.cell(page_width, 8, txt=school, ln=1, align="C")
    pdf.set_font("Times", size=11)
    pdf.cell(page_width, 7, txt=exam + " Exam Mark Sheet", ln=1, align="C")

    info_y = pdf.get_y() + 2
    pdf.set_fill_color(255, 255, 255)
    pdf.rect(pdf.l_margin, info_y, page_width, 30)
    pdf.set_xy(pdf.l_margin + 3, info_y + 3)
    pdf.set_font("Times", size=9)
    pdf.cell(page_width - 6, 6, txt="Name: {}".format(name.title()), ln=1)
    pdf.set_x(pdf.l_margin + 3)
    pdf.cell(
        page_width - 6,
        6,
        txt="Class: {}    Shift: {}".format(class_name, shift),
        ln=1,
    )
    pdf.set_x(pdf.l_margin + 3)
    pdf.cell(
        page_width - 6,
        6,
        txt="Roll: {}    Section: {}".format(roll, section),
        ln=1,
    )

    widths = [66, 15, 15, 15, 15, 16, 16, 11, 11]
    row_height = 7
    table_y = info_y + 34

    def format_value(value):
        if isinstance(value, float):
            return "{:.1f}".format(value) if not value.is_integer() else str(int(value))
        return str(value)

    def wrap_subject_name(subject):
        text = str(subject).strip()
        words = text.split()
        if len(text) <= 26:
            return text
        midpoint = len(words) // 2
        return "{}\n{}".format(
            " ".join(words[:midpoint]),
            " ".join(words[midpoint:])
        )

    def draw_row(y, values, fill=False, header=False):
        left = pdf.l_margin
        pdf.set_font("Times", size=6 if header else 7)
        for column, (value, width) in enumerate(zip(values, widths)):
            pdf.set_fill_color(235, 241, 245) if fill or header else pdf.set_fill_color(255, 255, 255)
            pdf.rect(left, y, width, row_height)
            pdf.set_xy(left + 2, y + 1)
            align = "L" if column == 0 else "C"
            text = format_value(value)
            if column == 0:
                text = wrap_subject_name(text)
            pdf.multi_cell(
                width - 4,
                3,
                txt=text,
                align=align,
            )
            left += width

    headers = [
        "Subject",
        "Full Mark",
        "Written",
        "MCQ",
        "Practical",
        "Sub Total",
        "Total",
        "LG",
        "GP",
    ]
    draw_row(table_y, headers, fill=True, header=True)

    y = table_y + row_height

    def ensure_space(height):
        nonlocal y
        if y + height <= pdf.h - pdf.b_margin:
            return
        pdf.add_page()
        pdf.set_font("Times", size=11)
        pdf.cell(page_width, 6, txt=school, ln=1, align="C")
        pdf.set_font("Times", size=9)
        pdf.cell(page_width, 6, txt=exam + " Exam Mark Sheet (continued)", ln=1, align="C")
        pdf.set_font("Times", size=8)
        pdf.cell(
            page_width,
            7,
            txt="Name: {}    Roll: {}    Class: {}    Shift: {}    Section: {}".format(
                name.title(), roll, class_name, shift, section
            ),
            ln=1,
        )
        y = pdf.get_y() + 4
        draw_row(y, headers, fill=True, header=True)
        y += row_height

    def component_full_mark(subject, component_name):
        distribution = load_mark_distribution(class_name).get(subject, {})
        normalized_component = str(component_name).strip().casefold()

        if subject.strip().casefold() in {"bangla", "english"}:
            paper_key = (
                "1st"
                if normalized_component.startswith("1st paper ")
                or normalized_component.startswith("first paper ")
                else "2nd"
            )
            paper = distribution.get("papers", {}).get(paper_key, {})
            if "mcq" in normalized_component:
                return paper.get("MCQ", 0)
            if "cq" in normalized_component or "written" in normalized_component:
                return paper.get("Written", 0)

        components = distribution.get("components", {})
        if "written" in normalized_component or "cq" in normalized_component:
            return components.get("Written", 0)
        if "mcq" in normalized_component:
            return components.get("MCQ", 0)
        if "practical" in normalized_component:
            return components.get("Practical", 0)
        return 0

    def component_label(component_name):
        normalized = str(component_name).strip().casefold()
        if "mcq" in normalized:
            return "MCQ"
        if "practical" in normalized:
            return "Practical"
        if "cq" in normalized or "written" in normalized:
            return "Written"
        return str(component_name).strip().upper()

    for index, (subject, mark, grade) in enumerate(zip(subjects, marks, gps), 1):
        subject_components = (components or {}).get(subject, [])
        if subject.strip().casefold() in {"bangla", "english"}:
            for paper_label, paper_key in (
                ("Bangla" if subject.casefold() == "bangla" else "English",
                 "1st"),
                ("Bangla" if subject.casefold() == "bangla" else "English",
                 "2nd"),
            ):
                paper_components = [
                    (component_name, component_mark)
                    for component_name, component_mark in subject_components
                    if (
                        paper_key == "1st"
                        and (
                            str(component_name).casefold().startswith("1st paper ")
                            or str(component_name).casefold().startswith("first paper ")
                        )
                    )
                    or (
                        paper_key == "2nd"
                        and (
                            str(component_name).casefold().startswith("2nd paper ")
                            or str(component_name).casefold().startswith("second paper ")
                        )
                    )
                ]
                if not paper_components:
                    continue

                values = {
                    "Written": "",
                    "MCQ": "",
                    "Practical": "",
                }
                first_full_mark = 0
                for component_name, component_mark in paper_components:
                    label = component_label(component_name)
                    values[label] = component_mark
                    first_full_mark = max(
                        first_full_mark,
                        component_full_mark(subject, component_name),
                    )
                full_mark = sum(
                    component_full_mark(subject, component_name)
                    for component_name, _component_mark in paper_components
                )
                paper_total = sum(
                    component_mark
                    for _component_name, component_mark in paper_components
                )
                if full_mark == 0:
                    full_mark = paper_total
                ensure_space(row_height)
                draw_row(
                    y,
                    [
                        "{} {} Paper".format(paper_label, paper_key),
                        full_mark,
                        values["Written"],
                        values["MCQ"],
                        values["Practical"],
                        paper_total,
                        paper_total,
                        "" if is_no_gpa_subject(subject) else grade,
                        "" if is_no_gpa_subject(subject) else letter_grade_to_gp(grade),
                    ],
                )
                y += row_height

            ensure_space(row_height)
            total_full_mark = sum(
                component_full_mark(subject, component_name)
                for component_name, _component_mark in subject_components
            )
            if total_full_mark == 0:
                total_full_mark = sum(
                    component_mark
                    for _component_name, component_mark in subject_components
                )
            draw_row(
                y,
                [
                    "{} Total".format(subject),
                    total_full_mark,
                    "",
                    "",
                    "",
                    sum(
                        component_mark
                        for _component_name, component_mark in subject_components
                    ),
                    sum(
                        component_mark
                        for _component_name, component_mark in subject_components
                    ),
                    "" if is_no_gpa_subject(subject) else grade,
                    "" if is_no_gpa_subject(subject) else letter_grade_to_gp(grade),
                ],
                fill=True,
            )
            y += row_height
        else:
            values = {"Written": "", "MCQ": "", "Practical": ""}
            for component_name, component_mark in subject_components:
                values[component_label(component_name)] = component_mark

            full_mark = sum(
                component_full_mark(subject, component_name)
                for component_name, _component_mark in subject_components
            )
            if full_mark == 0:
                full_mark = sum(
                    component_mark
                    for _component_name, component_mark in subject_components
                )
            subject_total = sum(
                component_mark
                for _component_name, component_mark in subject_components
            )
            ensure_space(row_height)
            draw_row(
                y,
                [
                    subject,
                    full_mark,
                    values["Written"],
                    values["MCQ"],
                    values["Practical"],
                    subject_total,
                    subject_total,
                    "" if is_no_gpa_subject(subject) else grade,
                    "" if is_no_gpa_subject(subject) else letter_grade_to_gp(grade),
                ],
            )
            y += row_height

    summary = [
        ["Total Marks", sum(marks) if total_marks is None else total_marks],
        ["GPA", "{:.2f}".format(gpa)],
        ["Grade", grade_name(gpa)],
        ["Merit Position", position],
    ]
    ensure_space(5 + len(summary) * row_height + 12)
    y += 2
    pdf.set_font("Times", size=8)
    for label, value in summary:
        pdf.rect(pdf.l_margin, y, 45, row_height)
        pdf.rect(pdf.l_margin + 45, y, page_width - 45, row_height)
        pdf.set_xy(pdf.l_margin + 2, y + 1)
        pdf.cell(41, row_height - 2, txt=label)
        pdf.set_xy(pdf.l_margin + 47, y + 1)
        pdf.cell(page_width - 49, row_height - 2, txt=format_value(value), align="C")
        y += row_height

    y += 4
    pdf.set_xy(pdf.l_margin, y)
    pdf.cell(page_width, 5, txt="--------------------------------", align="C", ln=1)
    pdf.cell(page_width, 5, txt="Signature of Head Teacher ({})".format(school), align="C", ln=1)
    destination = output_path / "mark_sheet_{}.pdf".format(roll)
    pdf.output(str(destination), dest="F")
    return destination
