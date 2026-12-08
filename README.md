# Result System

A desktop result-management application for creating exam workspaces, entering marks in
Excel, checking mark data, calculating GPAs and merit positions, and generating PDF mark
sheets.

## Requirements

- Python 3.10 or newer
- pandas
- openpyxl
- fpdf
- tkinter
- ttkbootstrap

Install dependencies:

```powershell
py -m pip install -r requirements.txt
```

## Run

```powershell
py app.py
```

## Exam workflow

1. Select **Create Exam** and enter the exam, school, class, shift, section, and student
   count.
2. Select the subjects. For each one, enter its Excel input-column names and total marks,
   and mark whether it is available as an optional subject.
   For split papers, configure Bangla with `1st Paper CQ`, `1st Paper MCQ`,
   `2nd Paper CQ`, and `2nd Paper MCQ`; configure English with `1st Paper Written`
   and `2nd Paper Written`.
3. The app creates an `exams/<exam-name>/` folder with `settings.txt` and a `data/`
   directory. `names.xlsx` contains each student's name and (when configured) a dropdown
   for that student's optional subject; each subject has its own workbook with the
   configured mark columns.
4. Enter student names, optional-subject selections, and marks in those workbooks. Open
   **Check Data** to verify completeness and ensure marks do not exceed subject totals.
5. Run **Calculation** only after the data check passes. The result workbook and mark-sheet
   PDFs are saved inside the selected exam folder. For Bangla and English configured with
   multiple input columns, both outputs show each paper component separately and show one
   combined subject total and GPA.
6. Use **Edit Exam** from the exam overview to update its details, subjects, columns, or
   student count. Matching names and marks are retained. Before workbook structure changes,
   the original input workbooks are copied to `data/archive/`; removed subjects and columns
   remain recoverable there.

Duplicate exam names receive a numeric suffix so previously created workbooks are never
reused. The app reads and writes exam workspaces under `exams/`; the older root-level
`settings.txt`, `data/`, and output files are left untouched. Renaming an exam changes its
displayed name but keeps its existing folder in place.
