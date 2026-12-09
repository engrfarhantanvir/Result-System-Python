# Result System

A desktop result-management application for creating exam workspaces, entering marks in
Excel, checking mark data, calculating GPAs and merit positions, and generating PDF mark
sheets.

## Requirements

- Python 3.10 or newer
- pandas
- openpyxl
- python-docx
- pywin32 on Windows
- tkinter
- ttkbootstrap
- Microsoft Word on Windows for PDF mark-sheet export

Install dependencies:

```powershell
py -m pip install -r requirements.txt
```

## Run

```powershell
py app.py
```

## Exam workflow

1. On startup, choose an active exam from **Exam List** and select **Open Exam** to view
   its details, or select **Create Exam** to make a new workspace. Enter the exam,
   school, optional school address, class, shift, section, and student count. A supplied
   address appears beneath the school name on mark sheets. For classes 9 and 10, select
   Science, Commerce, or Humanities; classes 6 to 8 have no group. The selected group is
   saved with the exam and shown on its mark sheets. Workspace pages appear in the sidebar
   after opening an exam; **Exam List** remains available for switching exams and marks
   the current workspace with a **SELECTED** label.
2. Select the subjects. For each one, enter its Excel input-column names and total marks,
   and mark whether it is available as an optional subject.
   For split papers, configure Bangla with `1st Paper CQ`, `1st Paper MCQ`,
   `2nd Paper CQ`, and `2nd Paper MCQ`; configure English with `1st Paper Written`
   and `2nd Paper Written`. The exam setup also has an optional **Require individual
   component pass** setting, off by default. When enabled, each MCQ, CQ/written, or
   practical component must reach one-third of its full mark (rounded) or that subject
   receives a failing grade.
3. The app creates a descriptive folder such as
   `exams/class10-science-a-half-yearly-morning/` with `settings.txt` and a `data/`
   directory. The folder name uses the class, selected group (if any), section, exam name,
   and shift. `names.xlsx` contains each student's name and (when configured) a dropdown
   for that student's optional subject; each subject has its own workbook with the
   configured mark columns.
4. Enter student names, optional-subject selections, and marks in those workbooks. Open
   **Check Data** to verify completeness and ensure marks do not exceed subject totals.
5. Open **Results** and run the calculation only after the data check passes. The result
   workbook and both DOCX and PDF mark sheets are saved inside the selected exam folder.
   Mark sheets follow the supplied
   academic-transcript layout: entered component and subject marks are printed unchanged,
   while the grand total retains the existing optional-subject adjustment. On Windows,
   Microsoft Word converts each DOCX to PDF; Word must be installed.
   For Bangla and English configured with multiple input columns, both outputs show each
   paper component separately and show one combined subject total and GPA.
6. Use **Exam List** or **Edit Exam** from the exam details page to update an exam's details,
   subjects, columns, or student count. Matching names and marks are retained. Before workbook
   structure changes, the original input workbooks are copied to `data/archive/`; removed
   subjects and columns remain recoverable there.
7. Use the **Manage Exams** grid to search and filter by class, group, section, shift, or
   active/archive status. Archive completed exams to hide them from the active list without
   deleting their workbooks or results; restore them whenever needed. Archived exam folders
   are kept under `exams/_archived/`. **Delete Exam** permanently removes only the selected
   exam and all of its files after confirmation; archive it instead if you may need it later.

Duplicate exam names receive a numeric suffix so previously created workbooks are never
reused. The app reads and writes exam workspaces under `exams/`; the older root-level
`settings.txt`, `data/`, and output files are left untouched. Renaming an exam changes its
displayed name but keeps its existing folder in place.
