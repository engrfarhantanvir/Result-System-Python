import os
import subprocess
import tkinter as tk
from tkinter import messagebox
from tkinter import ttk

import ttkbootstrap as ttkb

from config import (
    is_no_gpa_subject,
    load_mark_distribution,
    load_subject_map as load_distribution_subject_map,
    read_config,
)
from excel_store import entry_status
from exam_store import create_exam, list_exams, update_exam
from result_engine import calculate_results


COLORS = {
    "navy": "#16324F",
    "navy_dark": "#10263D",
    "teal": "#167D89",
    "emerald": "#2E8B57",
    "amber": "#C58A25",
    "red": "#C84C4C",
    "white": "#FFFFFF",
    "canvas": "#F4F7FA",
    "card": "#FFFFFF",
    "border": "#DCE5EC",
    "muted": "#60758A",
    "text": "#243746",
}


def load_subject_map(class_name):
    code_to_name = load_distribution_subject_map(class_name)
    name_to_code = {
        name: code for code, name in code_to_name.items()
    }
    return code_to_name, name_to_code


def split_paper_columns(subject, column_string):
    if str(subject).strip().casefold() not in {"bangla", "english"}:
            return None

    first_names = []
    second_names = []
    for name in [item.strip() for item in str(column_string).split(",") if item.strip()]:
            lower_name = name.casefold()
            if lower_name.startswith("1st paper "):
                first_names.append(name[len("1st Paper "):])
            elif lower_name.startswith("first paper "):
                first_names.append(name[len("First Paper "):])
            elif lower_name.startswith("2nd paper "):
                second_names.append(name[len("2nd Paper "):])
            elif lower_name.startswith("second paper "):
                second_names.append(name[len("Second Paper "):])
            else:
                first_names.append(name)
    return ",".join(first_names), ",".join(second_names)


def combine_paper_columns(subject, first_columns, second_columns):
    if str(subject).strip().casefold() not in {"bangla", "english"}:
            return str(first_columns).strip()

    paper_names = []
    for paper_label, column_string in (
            ("1st Paper", first_columns),
            ("2nd Paper", second_columns),
    ):
            for name in [item.strip() for item in str(column_string).split(",") if item.strip()]:
                lower_name = name.casefold()
                for prefix in ("1st paper ", "first paper ", "2nd paper ", "second paper "):
                    if lower_name.startswith(prefix):
                        name = name[len(prefix):].strip()
                        break
                paper_names.append("{} {}".format(paper_label, name))
    return ",".join(paper_names)


def subject_paper_components(class_name, subject):
    distribution = load_mark_distribution(class_name).get(subject, {})
    papers = distribution.get("papers", {})
    first = papers.get("1st", {})
    second = papers.get("2nd", {})

    if subject.casefold() == "bangla":
        first_columns = "CQ" if first.get("Written", 0) <= 0 else "CQ"
        if first.get("MCQ", 0) > 0:
            first_columns += ",MCQ"
        second_columns = "CQ" if second.get("Written", 0) <= 0 else "CQ"
        if second.get("MCQ", 0) > 0:
            second_columns += ",MCQ"
    else:
        first_columns = ",".join(
            name for name in ("Written", "MCQ", "Practical")
            if first.get(name, 0) > 0
        )
        second_columns = ",".join(
            name for name in ("Written", "MCQ", "Practical")
            if second.get(name, 0) > 0
        )
    return first_columns, second_columns


def subject_regular_components(class_name, subject):
    distribution = load_mark_distribution(class_name).get(subject, {})
    components = distribution.get("components", {})
    names = [
        name for name in ("Written", "MCQ", "Practical")
        if components.get(name, 0) > 0
    ]
    return ",".join(names)


def setup_subject_configuration(class_name, subject):
    distribution = load_mark_distribution(class_name).get(subject)
    if not distribution:
        subject_key = str(subject).strip().casefold()
        if subject_key in {"bangla", "english"}:
            if subject_key == "bangla":
                columns = "1st Paper CQ,1st Paper MCQ,2nd Paper CQ,2nd Paper MCQ"
            else:
                columns = "1st Paper Written,2nd Paper Written"
            return columns, 200.0
        return "written,mcq", 100.0

    papers = distribution.get("papers", {})
    if papers:
        paper_columns = []
        for paper_label, paper_key in (("1st Paper", "1st"), ("2nd Paper", "2nd")):
            paper = papers.get(paper_key, {})
            for component in ("Written", "MCQ", "Practical"):
                if paper.get(component, 0) <= 0:
                    continue
                if component == "Written":
                    component_name = "CQ" if subject.casefold() == "bangla" else "Written"
                else:
                    component_name = component
                paper_columns.append("{} {}".format(paper_label, component_name))
        return ",".join(paper_columns), float(distribution.get("total", 100.0))

    components = distribution.get("components", {})
    component_names = []
    for component in ("Written", "MCQ", "Practical"):
        if components.get(component, 0) <= 0:
            continue
        component_names.append(
            "written" if component == "Written" else component.lower()
        )
    return ",".join(component_names), float(distribution.get("total", 100.0))


def open_path(path):
    path = os.path.abspath(path)
    if not os.path.exists(path):
        messagebox.showerror("Open", "The requested path does not exist.")
        return
    if os.name == "nt":
        os.startfile(path)
    else:
        subprocess.Popen(["xdg-open", path])


class ResultSystemApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Digital Result System")
        self.root.minsize(900, 620)
        self.open_full_screen()
        self.current_page = None
        self.nav_buttons = {}
        self.selected_exam_dir = None

        style = ttk.Style(root)
        style.configure("App.TFrame", background=COLORS["canvas"])
        style.configure("Sidebar.TFrame", background=COLORS["navy"])
        style.configure("Card.TFrame", background=COLORS["card"], borderwidth=1)
        style.configure(
            "Title.TLabel",
            background=COLORS["canvas"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 20, "bold"),
        )
        style.configure(
            "Subtitle.TLabel",
            background=COLORS["canvas"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 10),
        )
        style.configure(
            "CardTitle.TLabel",
            background=COLORS["card"],
            foreground=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
        )
        style.configure(
            "CardValue.TLabel",
            background=COLORS["card"],
            foreground=COLORS["navy"],
            font=("Segoe UI", 16, "bold"),
        )
        style.configure(
            "Status.TLabel",
            background=COLORS["card"],
            foreground=COLORS["text"],
            font=("Segoe UI", 10),
            padding=8,
        )

        style.configure(
            "Primary.TButton",
            background=COLORS["teal"],
            foreground=COLORS["white"],
            padding=(14, 9),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#116B75"), ("disabled", "#9BB1BA")],
        )
        style.configure(
            "Success.TButton",
            background=COLORS["emerald"],
            foreground=COLORS["white"],
            padding=(12, 8),
        )
        style.map("Success.TButton", background=[("active", "#256E48")])

        self.root.configure(background=COLORS["canvas"])
        self.sidebar = ttk.Frame(root, style="Sidebar.TFrame", width=220)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand = tk.Frame(self.sidebar, bg=COLORS["navy"], height=116)
        brand.pack(fill="x", padx=18, pady=10)
        brand.pack_propagate(False)
        tk.Label(
            brand,
            text="DIGITAL",
            bg=COLORS["navy"],
            fg="#A9DDE2",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            brand,
            text="Result System",
            bg=COLORS["navy"],
            fg=COLORS["white"],
            font=("Segoe UI", 16, "bold"),
        ).pack(anchor="w", pady=10)

        nav_items = [
            ("check", "Overview"),
            ("setup", "Create Exam"),
            ("status", "Check Data"),
            ("calculation", "Calculation"),
        ]
        for key, label in nav_items:
            button = tk.Button(
                self.sidebar,
                text="  " + label,
                anchor="w",
                relief="flat",
                bd=0,
                cursor="hand2",
                bg=COLORS["navy"],
                fg="#EAF1F5",
                activebackground=COLORS["teal"],
                activeforeground=COLORS["white"],
                font=("Segoe UI", 10, "bold"),
                padx=18,
                pady=10,
                command=lambda page_key=key: self.show_page(page_key),
            )
            button.pack(fill="x", padx=12, pady=3)
            self.nav_buttons[key] = button

        tk.Frame(
            self.sidebar,
            bg=COLORS["navy"],
        ).pack(expand=True, fill="both")
        tk.Label(
            self.sidebar,
            text="Local desktop workspace",
            bg=COLORS["navy"],
            fg="#A9BBC8",
            font=("Segoe UI", 8),
        ).pack(pady=10)

        self.content = ttk.Frame(root, style="App.TFrame")
        self.content.pack(side="left", fill="both", expand=True)
        self.page_container = self.content
        self.show_page("check")

    def open_full_screen(self):
        self.root.update_idletasks()
        try:
            self.root.state("zoomed")
        except tk.TclError:
            screen_width = self.root.winfo_screenwidth()
            screen_height = self.root.winfo_screenheight()
            self.root.geometry("{}x{}".format(screen_width, screen_height))

    def clear_content(self):
        for widget in self.page_container.winfo_children():
            widget.destroy()
        self.content = self.page_container

    def create_scrollable_page(self):
        outer = ttk.Frame(self.content, style="App.TFrame")
        outer.pack(fill="both", expand=True)
        outer.grid_rowconfigure(0, weight=1)
        outer.grid_columnconfigure(0, weight=1)

        canvas = tk.Canvas(
            outer,
            bg=COLORS["canvas"],
            highlightthickness=0,
            bd=0,
        )
        self.active_canvas = canvas
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        page = tk.Frame(canvas, bg=COLORS["canvas"])
        window_id = canvas.create_window((0, 0), window=page, anchor="nw")
        can_scroll = False

        def update_scroll_state(_event=None):
            nonlocal can_scroll
            canvas.configure(scrollregion=canvas.bbox("all"))
            bbox = canvas.bbox("all")
            if not bbox:
                can_scroll = False
                scrollbar.grid_remove()
                return
            content_height = bbox[3] - bbox[1]
            canvas_height = canvas.winfo_height()
            can_scroll = content_height > canvas_height + 1
            if can_scroll:
                scrollbar.grid()
                outer.grid_columnconfigure(1, weight=0)
            else:
                scrollbar.grid_remove()
                canvas.yview_moveto(0)

        def configure_canvas_width(event):
            canvas.itemconfigure(window_id, width=event.width)
            page.configure(width=event.width)
            update_scroll_state()

        def on_mouse_wheel(event):
            if not can_scroll:
                canvas.yview_moveto(0)
                return "break"
            if event.delta:
                canvas.yview_scroll(-int(event.delta / 120) * 3, "units")
            else:
                canvas.yview_scroll(3, "units")
            return "break"

        def on_scroll_up(_event):
            if can_scroll:
                canvas.yview_scroll(-3, "units")
            return "break"

        def on_scroll_down(_event):
            if can_scroll:
                canvas.yview_scroll(3, "units")
            return "break"

        page.bind("<Configure>", update_scroll_state)
        def configure_canvas(event):
            configure_canvas_width(event)

        canvas.bind("<Configure>", configure_canvas)
        self.root.bind_all("<MouseWheel>", on_mouse_wheel)
        self.root.bind_all("<Button-4>", on_scroll_up)
        self.root.bind_all("<Button-5>", on_scroll_down)

        self.content = page
        def reset_scroll_position():
            if canvas.winfo_exists():
                canvas.configure(scrollregion=canvas.bbox("all"))
                canvas.yview_moveto(0)

        self.root.after_idle(reset_scroll_position)

    def set_nav_active(self, key):
        for name, button in self.nav_buttons.items():
            button.configure(
                bg=COLORS["teal"] if name == key else COLORS["navy"],
                fg=COLORS["white"] if name == key else "#EAF1F5",
            )

    def show_page(self, key):
        self.root.unbind_all("<MouseWheel>")
        self.root.unbind_all("<Button-4>")
        self.root.unbind_all("<Button-5>")
        self.set_nav_active("setup" if key in {"edit", "duplicate"} else key)
        self.current_page = key
        self.clear_content()
        self.create_scrollable_page()
        if key == "check":
            self.show_check()
        elif key == "setup":
            self.show_setup()
        elif key == "edit":
            self.show_setup(editing=True)
        elif key == "duplicate":
            self.show_setup(duplicating=True)
        elif key == "status":
            self.show_status()
        elif key == "calculation":
            self.show_calculation()

        def reset_active_canvas():
            canvas = getattr(self, "active_canvas", None)
            if canvas is not None and canvas.winfo_exists():
                canvas.configure(scrollregion=canvas.bbox("all"))
                canvas.yview_moveto(0)

        self.root.after_idle(reset_active_canvas)

    def page_header(self, title, subtitle):
        header = ttk.Frame(self.content, style="App.TFrame")
        header.pack(fill="x", padx=28, pady=10)
        ttk.Label(header, text=title, style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text=subtitle, style="Subtitle.TLabel").pack(anchor="w", pady=10)
        ttk.Separator(self.content).pack(fill="x", padx=28, pady=10)

    def create_card(self, parent, title, value, accent):
        column = len(parent.winfo_children())
        parent.grid_columnconfigure(column, weight=1)
        card = tk.Frame(
            parent,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=16,
            pady=14,
        )
        card.grid(row=0, column=column, sticky="nsew", padx=0)
        tk.Frame(card, bg=accent, width=5).pack(side="left", fill="y", padx=10)
        text = tk.Frame(card, bg=COLORS["card"])
        text.pack(side="left", fill="both", expand=True)
        tk.Label(
            text,
            text=title.upper(),
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w")
        tk.Label(
            text,
            text=value,
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 16, "bold"),
        ).pack(anchor="w", pady=10)
        return card

    def exam_label(self, exam_path):
        try:
            settings = read_config(exam_path / "settings.txt")
            return "{} | Class {} | {} | Section {}".format(
                settings["Exam"],
                settings["Class"],
                settings.get("Shift", ""),
                settings["Section"],
            )
        except (OSError, ValueError):
            return exam_path.name

    def current_exam(self):
        if self.selected_exam_dir is None:
            raise ValueError("Create or select an exam first.")
        try:
            settings = read_config(self.selected_exam_dir / "settings.txt")
        except (FileNotFoundError, ValueError):
            settings = {
                "School": "",
                "Class": "10",
                "Shift": "",
                "Section": "",
                "Exam": self.selected_exam_dir.name.replace("-", " ").title(),
                "Number of Students": "1",
                "Subjects": "",
                "Excel": "",
                "Totals": "",
                "Optional Subjects": "",
                "_Subjects": [],
                "_Excel": [],
                "_Totals": [],
                "_OptionalSubjects": [],
                "_StudentCount": 1,
            }
        return settings, self.selected_exam_dir

    def show_check(self):
        self.page_header("Exams", "Choose an exam or create a new exam.")
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=8)

        exam_paths = list_exams()
        if self.selected_exam_dir not in exam_paths:
            self.selected_exam_dir = exam_paths[0] if exam_paths else None

        selector = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=16,
            pady=12,
        )
        selector.pack(fill="x", pady=10)
        tk.Label(
            selector,
            text="SELECT EXAM",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(0, 12))
        if exam_paths:
            exam_labels = [self.exam_label(path) for path in exam_paths]
            selected_index = exam_paths.index(self.selected_exam_dir)
            exam_picker = ttk.Combobox(
                selector,
                values=exam_labels,
                state="readonly",
                width=48,
            )
            exam_picker.current(selected_index)
            exam_picker.pack(side="left", fill="x", expand=True)

            def choose_exam(_event=None):
                index = exam_picker.current()
                if 0 <= index < len(exam_paths):
                    self.selected_exam_dir = exam_paths[index]
                    self.show_page("check")

            exam_picker.bind("<<ComboboxSelected>>", choose_exam)
        ttk.Button(
            selector,
            text="Create Exam",
            style="Primary.TButton",
            command=lambda: self.show_page("setup"),
        ).pack(side="right", padx=(12, 0))
        if self.selected_exam_dir is not None:
            ttk.Button(
                selector,
                text="Edit Exam",
                command=lambda: self.show_page("edit"),
            ).pack(side="right", padx=(12, 0))
            ttk.Button(
                selector,
                text="Duplicate Exam",
                command=lambda: self.show_page("duplicate"),
            ).pack(side="right", padx=(12, 0))

        if self.selected_exam_dir is None:
            tk.Label(
                body,
                text="Create an exam to prepare its own mark-entry workbooks.",
                bg=COLORS["canvas"],
                fg=COLORS["muted"],
                font=("Segoe UI", 11),
            ).pack(anchor="w", pady=14)
            return

        try:
            settings, _exam_path = self.current_exam()
        except Exception as error:
            card = tk.Frame(
                body,
                bg=COLORS["card"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
            )
            card.pack(fill="x", pady=8)
            tk.Label(
                card,
                text="Exam setup needs attention",
                bg=COLORS["card"],
                fg=COLORS["red"],
                font=("Segoe UI", 14, "bold"),
                padx=18,
                pady=12,
            ).pack(anchor="w")
            tk.Label(
                card,
                text=str(error),
                bg=COLORS["card"],
                fg=COLORS["muted"],
                padx=18,
            ).pack(anchor="w", pady=10)
            ttk.Button(
                card,
                text="Create Exam",
                style="Primary.TButton",
                command=lambda: self.show_page("setup"),
            ).pack(anchor="w", padx=18, pady=10)
            return

        cards = tk.Frame(body, bg=COLORS["canvas"])
        cards.pack(fill="x", pady=10)
        self.create_card(cards, "School", settings["School"], COLORS["teal"])
        self.create_card(cards, "Class", "Class " + settings["Class"], COLORS["navy"])
        self.create_card(cards, "Students", settings["Number of Students"], COLORS["emerald"])

        exam_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        exam_card.pack(fill="x", pady=10)
        tk.Label(
            exam_card,
            text="EXAM INFORMATION",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=10,
        ).pack(anchor="w")

        details = tk.Frame(exam_card, bg=COLORS["card"], padx=16, pady=10)
        details.pack(fill="x")
        values = [
            ("Exam", settings["Exam"]),
            ("Shift", settings.get("Shift", "")),
            ("Section", settings["Section"]),
            ("Subjects", str(len(settings["_Subjects"]))),
        ]
        for index, (label, value) in enumerate(values):
            details.grid_columnconfigure(index, weight=1)
            tk.Label(
                details,
                text=label.upper(),
                bg=COLORS["card"],
                fg=COLORS["muted"],
                font=("Segoe UI", 8, "bold"),
            ).grid(row=0, column=index, sticky="w")
            tk.Label(
                details,
                text=value,
                bg=COLORS["card"],
                fg=COLORS["text"],
                font=("Segoe UI", 11, "bold"),
            ).grid(row=1, column=index, sticky="w", pady=10)

        subject_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        subject_card.pack(fill="both", expand=True)
        tk.Label(
            subject_card,
            text="SUBJECTS",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=10,
        ).pack(anchor="w")

        table = tk.Frame(subject_card, bg=COLORS["card"], padx=16, pady=10)
        table.pack(fill="both", expand=True)
        for column, title in enumerate(("Subject", "Mark Columns", "Total")):
            tk.Label(
                table,
                text=title,
                bg="#EDF3F7",
                fg=COLORS["navy"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=7,
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=10)
            table.grid_columnconfigure(column, weight=1)
        for row, (subject, columns, total) in enumerate(
            zip(settings["_Subjects"], settings["_Excel"], settings["_Totals"]), 1
        ):
            values = (subject, columns, total)
            for column, value in enumerate(values):
                tk.Label(
                    table,
                    text=value,
                    bg=COLORS["card"],
                    fg=COLORS["text"],
                    font=("Segoe UI", 9),
                    padx=8,
                    pady=5,
                    anchor="w",
                ).grid(row=row, column=column, sticky="ew", padx=10, pady=10)

    def show_setup(self, editing=False, duplicating=False):
        title = "Edit Exam" if editing else (
            "Duplicate Exam" if duplicating else "Create Exam"
        )
        subtitle = (
            "Update details or workbook settings. Matching entries are kept; original workbooks are archived."
            if editing
            else (
                "Review the copied setup, change the exam name if needed, and create a new exam."
                if duplicating
                else "Set up an exam and prepare its mark-entry workbooks."
            )
        )
        self.page_header(title, subtitle)
        container = ttk.Frame(self.content, style="App.TFrame")
        container.pack(fill="both", expand=True, padx=28, pady=8)

        existing_settings = {}
        exam_path = None
        if editing or duplicating:
            try:
                existing_settings, exam_path = self.current_exam()
            except Exception as error:
                messagebox.showerror(title, str(error))
                self.show_page("check")
                return

        exam_card = tk.Frame(
            container,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        exam_card.pack(fill="x", pady=10)
        tk.Label(
            exam_card,
            text="EXAM INFORMATION",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=10,
        ).pack(anchor="w")

        exam_grid = tk.Frame(exam_card, bg=COLORS["card"], padx=16, pady=10)
        exam_grid.pack(fill="x")
        fields = {}
        labels = [
            ("School", "School name"),
            ("Exam", "Exam name"),
            ("Shift", "Shift"),
            ("Section", "Section"),
            ("Number of Students", "Student count"),
        ]
        for index, (key, label) in enumerate(labels):
            row = index // 2
            column = (index % 2) * 2
            exam_grid.grid_columnconfigure(column + 1, weight=1)
            tk.Label(
                exam_grid,
                text=label,
                bg=COLORS["card"],
                fg=COLORS["text"],
                font=("Segoe UI", 9),
            ).grid(row=row, column=column, sticky="w", padx=10, pady=5)
            entry = ttk.Entry(exam_grid, width=28)
            entry.insert(0, existing_settings.get(key, ""))
            entry.grid(row=row, column=column + 1, sticky="ew", padx=10, pady=5)
            fields[key] = entry

        tk.Label(
            exam_grid,
            text="Class",
            bg=COLORS["card"],
            fg=COLORS["text"],
            font=("Segoe UI", 9),
        ).grid(row=3, column=0, sticky="w", pady=5)
        class_var = tk.StringVar(value=existing_settings.get("Class", "6"))
        ttk.Combobox(
            exam_grid,
            textvariable=class_var,
            values=("6", "7", "8", "9", "10"),
            state="readonly",
            width=12,
        ).grid(row=3, column=1, sticky="w", pady=5)

        subject_card = tk.Frame(
            container,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        subject_card.pack(fill="both", expand=True)
        subject_card.grid_columnconfigure(0, weight=1)
        subject_card.grid_columnconfigure(1, weight=2)
        subject_card.grid_rowconfigure(1, weight=1)

        tk.Label(
            subject_card,
            text="SUBJECTS",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=10,
        ).grid(row=0, column=0, columnspan=2, sticky="w")

        subject_frame = tk.Frame(subject_card, bg=COLORS["card"], padx=16, pady=10)
        subject_frame.grid(row=1, column=0, sticky="nsew")
        subject_check_vars = {}

        details_frame = tk.Frame(subject_card, bg=COLORS["card"], padx=16, pady=10)
        details_frame.grid(row=1, column=1, sticky="nsew")
        tk.Label(
            details_frame,
            text="Selected subject details",
            bg=COLORS["card"],
            fg=COLORS["text"],
            font=("Segoe UI", 9, "bold"),
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=10)

        detail_entries = []
        existing_subjects = existing_settings.get("_Subjects", [])
        existing_columns = existing_settings.get("_Excel", [])
        existing_totals = existing_settings.get("_Totals", [])

        def refresh_subjects(*_):
            for widget in subject_frame.winfo_children():
                widget.destroy()
            subject_check_vars.clear()
            code_to_name, _ = load_subject_map(class_var.get())
            for code in sorted(code_to_name):
                subject = code_to_name[code]
                selected = (editing or duplicating) and subject in existing_subjects
                subject_var = tk.BooleanVar(value=selected)
                subject_check_vars[subject] = subject_var
                subject_check = tk.Checkbutton(
                    subject_frame,
                    text=("✓ " if selected else "☐ ") + "{} {}".format(code, subject),
                    variable=subject_var,
                    indicatoron=False,
                    selectcolor=COLORS["teal"],
                    activebackground="#DDEEEF",
                    relief="flat",
                    anchor="w",
                    padx=8,
                    pady=4,
                    font=("Segoe UI", 9),
                    fg=COLORS["text"],
                    bg=COLORS["card"],
                    activeforeground=COLORS["text"],
                )

                def toggle_subject_mark(
                    subject_checkbox=subject_check,
                    subject_variable=subject_var,
                    code=code,
                    subject=subject,
                ):
                    mark = "✓ " if subject_variable.get() else "☐ "
                    subject_checkbox.configure(
                        text=mark + "{} {}".format(code, subject)
                    )
                    refresh_details()

                subject_check.configure(command=toggle_subject_mark)
                subject_check.pack(fill="x", anchor="w", pady=2)
            refresh_details()

        def refresh_details(_event=None):
            for widget in details_frame.winfo_children()[1:]:
                widget.destroy()
            detail_entries.clear()

            selected_subjects = [
                subject
                for subject, subject_var in subject_check_vars.items()
                if subject_var.get()
            ]
            if not selected_subjects:
                tk.Label(
                    details_frame,
                    text="Check subjects in the left list.",
                    bg=COLORS["card"],
                    fg=COLORS["muted"],
                    font=("Segoe UI", 9),
                ).grid(row=1, column=0, columnspan=4, sticky="w", pady=8)
                return

            headers = ("Subject", "Mark columns", "Full mark")
            for column, header in enumerate(headers):
                tk.Label(
                    details_frame,
                    text=header,
                    bg="#EDF3F7",
                    fg=COLORS["navy"],
                    font=("Segoe UI", 8, "bold"),
                    padx=6,
                    pady=6,
                ).grid(row=1, column=column, sticky="ew", padx=10)
                details_frame.grid_columnconfigure(column, weight=1)

            for detail_row, subject in enumerate(selected_subjects, 2):
                tk.Label(
                    details_frame,
                    text=subject,
                    bg=COLORS["card"],
                    fg=COLORS["text"],
                    font=("Segoe UI", 8),
                    padx=4,
                    pady=5,
                ).grid(row=detail_row, column=0, sticky="w")

                mark_columns, total_marks = setup_subject_configuration(
                    class_var.get(),
                    subject,
                )
                tk.Label(
                    details_frame,
                    text=mark_columns,
                    bg=COLORS["card"],
                    fg=COLORS["text"],
                    font=("Segoe UI", 8),
                    padx=4,
                    pady=5,
                ).grid(row=detail_row, column=1, sticky="w")
                tk.Label(
                    details_frame,
                    text=str(
                        int(total_marks)
                        if float(total_marks).is_integer()
                        else total_marks
                    ),
                    bg=COLORS["card"],
                    fg=COLORS["text"],
                    font=("Segoe UI", 8),
                    padx=4,
                    pady=5,
                ).grid(row=detail_row, column=2, sticky="w")
                detail_entries.append(
                    (subject, mark_columns, None, str(
                        int(total_marks)
                        if float(total_marks).is_integer()
                        else total_marks
                    ))
                )

        class_var.trace_add("write", refresh_subjects)
        refresh_subjects()

        def save_setup():
            subjects = [item[0] for item in detail_entries]
            if not subjects:
                messagebox.showerror(title, "Select at least one subject.")
                return

            required_fields = {
                "School": fields["School"].get().strip(),
                "Exam": fields["Exam"].get().strip(),
                "Shift": fields["Shift"].get().strip(),
                "Section": fields["Section"].get().strip(),
            }
            missing = [label for label, value in required_fields.items() if not value]
            if missing:
                messagebox.showerror(
                    title,
                    "Please complete: " + ", ".join(missing),
                )
                return

            try:
                student_count = int(fields["Number of Students"].get())
                if student_count <= 0:
                    raise ValueError
                distributions = [
                    setup_subject_configuration(class_var.get(), subject)
                    for subject in subjects
                ]
                mark_columns = [columns for columns, _total in distributions]
                totals = [
                    str(
                        int(total)
                        if float(total).is_integer()
                        else total
                    )
                    for _columns, total in distributions
                ]
                optional_subjects = [
                    subject for subject in subjects
                    if not is_no_gpa_subject(subject)
                ]
                if any(not columns for columns in mark_columns):
                    raise ValueError("A mark-column field is empty")
                for columns in mark_columns:
                    column_names = [name.strip() for name in columns.split(",")]
                    if any(not name for name in column_names):
                        raise ValueError("Mark columns must be comma-separated names")
                    if "/" in columns:
                        raise ValueError("Mark-column names cannot contain /")
                    if len(set(column_names)) != len(column_names):
                        raise ValueError("Mark columns must be unique within a subject")
                for total in totals:
                    if float(total) <= 0:
                        raise ValueError("Total marks must be positive")
            except ValueError as error:
                messagebox.showerror(
                    title,
                    str(error) or "Student count and total marks must be valid positive numbers.",
                )
                return

            content = {
                "School": required_fields["School"],
                "Class": class_var.get(),
                "Shift": required_fields["Shift"],
                "Section": required_fields["Section"],
                "Exam": required_fields["Exam"],
                "Number of Students": str(student_count),
                "Subjects": "|".join(subjects),
                "Excel": "/".join(mark_columns),
                "Totals": ",".join(totals),
                "Optional Subjects": "|".join(optional_subjects),
            }
            try:
                if editing:
                    archive_path = update_exam(exam_path, content)
                    message = "Exam updated. Matching workbook entries were preserved."
                    if archive_path is not None:
                        message += "\nA pre-edit copy of the input workbooks is in:\n{}".format(
                            archive_path
                        )
                    messagebox.showinfo("Edit Exam", message)
                else:
                    self.selected_exam_dir = create_exam(content)
                    messagebox.showinfo(
                        title,
                        (
                            "Exam duplicated. Its new mark-entry workbooks are ready."
                            if duplicating
                            else "Exam created. Its mark-entry workbooks are ready."
                        ),
                    )
                self.show_page("check")
            except Exception as error:
                messagebox.showerror(title, str(error))

        action_frame = tk.Frame(subject_card, bg=COLORS["card"], padx=16, pady=10)
        action_frame.grid(row=2, column=0, columnspan=2, sticky="ew")
        ttk.Button(
            action_frame,
            text="Cancel",
            command=lambda: self.show_page("check"),
        ).pack(side="left")
        ttk.Button(
            action_frame,
            text=(
                "Save Exam Changes"
                if editing
                else (
                    "Duplicate Exam and Excel Files"
                    if duplicating
                    else "Create Exam and Excel Files"
                )
            ),
            style="Primary.TButton",
            command=save_setup,
        ).pack(side="right")

    def show_status(self):
        self.page_header("Check Data", "Validate the selected exam's mark-entry workbooks.")
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=8)
        exam_path = None
        try:
            settings, exam_path = self.current_exam()
            messages = entry_status(
                data_dir=exam_path / "data",
                subjects=settings["_Subjects"],
                mark_columns=settings["_Excel"],
                totals=settings["_Totals"],
                student_count=settings["_StudentCount"],
                optional_subjects=settings["_OptionalSubjects"],
            )
        except Exception as error:
            messages = [str(error)]

        cards = tk.Frame(body, bg=COLORS["canvas"])
        cards.pack(fill="x", pady=10)
        complete = sum(message.startswith("All data") for message in messages)
        missing = len(messages) - complete
        self.create_card(cards, "Complete", str(complete), COLORS["emerald"])
        self.create_card(cards, "Needs Attention", str(missing), COLORS["amber"])
        self.create_card(cards, "Check Items", str(len(messages)), COLORS["navy"])

        list_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        list_card.pack(fill="both", expand=True)
        tk.Label(
            list_card,
            text="DATA CHECK",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=10,
        ).pack(anchor="w")

        for message in messages:
            is_complete = message.startswith("All data")
            row = tk.Frame(
                list_card,
                bg=COLORS["card"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=12,
                pady=8,
            )
            row.pack(fill="x", padx=16, pady=10)
            accent = COLORS["emerald"] if is_complete else COLORS["amber"]
            tk.Frame(row, bg=accent, width=5).pack(side="left", fill="y", padx=10)
            tk.Label(
                row,
                text=message,
                bg=COLORS["card"],
                fg=COLORS["text"],
                font=("Segoe UI", 10, "bold"),
                anchor="w",
            ).pack(side="left", fill="x", expand=True)

        if exam_path is not None:
            ttk.Button(
                body,
                text="Open This Exam's Data Folder",
                command=lambda path=exam_path: open_path(path / "data"),
            ).pack(anchor="w", pady=12)

    def show_calculation(self):
        self.page_header("Calculation", "Generate the result sheet and individual PDF mark sheets.")
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=8)

        intro = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=16,
            pady=16,
        )
        intro.pack(fill="x", pady=10)
        tk.Label(
            intro,
            text="Ready to calculate",
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")
        tk.Label(
            intro,
            text="Check the selected exam's marks first. Results and PDFs are saved inside that exam's folder.",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=10)

        action = tk.Frame(intro, bg=COLORS["card"])
        action.pack(anchor="w")
        progress = ttk.Progressbar(action, mode="indeterminate", length=220)

        def calculate():
            button.configure(state="disabled")
            progress.pack(side="left", padx=10)
            progress.start(10)
            body.update_idletasks()
            try:
                settings, exam_path = self.current_exam()
                messages = entry_status(
                    data_dir=exam_path / "data",
                    subjects=settings["_Subjects"],
                    mark_columns=settings["_Excel"],
                    totals=settings["_Totals"],
                    student_count=settings["_StudentCount"],
                    optional_subjects=settings["_OptionalSubjects"],
                )
                incomplete = [
                    message
                    for message in messages
                    if not message.startswith("All data is present")
                ]
                if incomplete:
                    raise ValueError(
                        "Complete the data check before calculation:\n"
                        + "\n".join(incomplete)
                    )
                info = calculate_results(
                    settings=settings,
                    generate_pdfs=True,
                    data_dir=exam_path / "data",
                    output_dir=exam_path,
                    mark_sheet_dir=exam_path / "mark_sheets",
                )
                progress.stop()
                progress.pack_forget()
                button.configure(state="normal")
                show_results(info)
            except Exception as error:
                progress.stop()
                progress.pack_forget()
                button.configure(state="normal")
                messagebox.showerror("Calculation", str(error))
                show_error(str(error))

        button = ttk.Button(
            action,
            text="Start Calculation",
            style="Primary.TButton",
            command=calculate,
        )
        button.pack(side="left")

        result_area = tk.Frame(body, bg=COLORS["canvas"])
        result_area.pack(fill="both", expand=True)

        def clear_result_area():
            for widget in result_area.winfo_children():
                widget.destroy()

        def show_error(error):
            clear_result_area()
            card = tk.Frame(
                result_area,
                bg=COLORS["card"],
                highlightbackground=COLORS["red"],
                highlightthickness=1,
                padx=16,
                pady=16,
            )
            card.pack(fill="x", pady=8)
            tk.Label(
                card,
                text="Calculation failed",
                bg=COLORS["card"],
                fg=COLORS["red"],
                font=("Segoe UI", 12, "bold"),
            ).pack(anchor="w")
            tk.Label(
                card,
                text=error,
                bg=COLORS["card"],
                fg=COLORS["text"],
                justify="left",
            ).pack(anchor="w", pady=10)

        def show_results(info):
            clear_result_area()
            cards = tk.Frame(result_area, bg=COLORS["canvas"])
            cards.pack(fill="x", pady=10)
            self.create_card(cards, "Passed", str(info["passed"]), COLORS["emerald"])
            self.create_card(cards, "Failed", str(info["failed"]), COLORS["red"])
            self.create_card(cards, "Pass Percentage", "{:.2f}%".format(info["pass_percentage"]), COLORS["teal"])
            self.create_card(cards, "A+", str(info["gpa_five_count"]), COLORS["amber"])

            first_card = tk.Frame(
                result_area,
                bg=COLORS["card"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=16,
                pady=16,
            )
            first_card.pack(fill="x")
            tk.Label(
                first_card,
                text="FIRST POSITION",
                bg=COLORS["card"],
                fg=COLORS["muted"],
                font=("Segoe UI", 8, "bold"),
            ).pack(anchor="w")
            tk.Label(
                first_card,
                text=info["first_name"].title(),
                bg=COLORS["card"],
                fg=COLORS["navy"],
                font=("Segoe UI", 16, "bold"),
            ).pack(anchor="w", pady=10)
            tk.Label(
                first_card,
                text="GPA: {:.2f}".format(info["first_gpa"]),
                bg=COLORS["card"],
                fg=COLORS["text"],
            ).pack(anchor="w")

            output_actions = tk.Frame(first_card, bg=COLORS["card"])
            output_actions.pack(anchor="w", pady=10)
            ttk.Button(
                output_actions,
                text="Open Result Sheet",
                style="Success.TButton",
                command=lambda: open_path(self.selected_exam_dir / "result_sheet.xlsx"),
            ).pack(side="left", padx=10)
            ttk.Button(
                output_actions,
                text="Open Mark Sheets",
                command=lambda: open_path(self.selected_exam_dir / "mark_sheets"),
            ).pack(side="left")


def create_app():
    root = ttkb.Window(
        title="Digital Result System",
        themename="cosmo",
        minsize=(900, 620),
    )
    app = ResultSystemApp(root)
    return root, app


if __name__ == "__main__":
    app_root, app = create_app()
    app_root.mainloop()
