import os
import queue
import re
import subprocess
import tkinter as tk
import threading
from datetime import datetime
from tkinter import messagebox
from tkinter import ttk

import ttkbootstrap as ttkb

from config import (
    GROUP_OPTIONS,
    canonical_subject_name,
    get_subject_distribution,
    group_options,
    load_fourth_subject_map,
    load_mark_distribution,
    load_subject_display_map,
    load_subject_workbook_names,
    load_subject_map as load_distribution_subject_map,
    read_config,
)
from excel_store import entry_status
from exam_store import (
    archive_exam,
    create_exam,
    delete_exam,
    list_archived_exams,
    list_exams,
    restore_exam,
    update_exam,
)
from result_engine import calculate_results, load_calculation_summary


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

_RELIGION_SUBJECTS = {
    "Islam and Moral Education",
    "Hindu Religion and Moral Education",
    "Buddhist Religion and Moral Education",
    "Christian Religion and Moral Education",
    "Religion and Moral Education",
    "Religion",
}


def _is_religion_subject(subject):
    return str(subject).strip().casefold() in {
        name.casefold() for name in _RELIGION_SUBJECTS
    }


def display_subject_name(subject):
    if _is_religion_subject(subject):
        return "Religion"
    return canonical_subject_name(subject)


def _exam_subject_display_name(subject, subject_display_names):
    mapped_name = subject_display_names.get(subject)
    if _is_religion_subject(subject) or _is_religion_subject(mapped_name):
        return "Religion"
    if mapped_name is not None:
        return mapped_name
    return display_subject_name(subject)


def _collapse_religion_subjects(code_to_name, preferred_subject=None):
    religion_entries = [
        (code, name)
        for code, name in code_to_name.items()
        if _is_religion_subject(name)
    ]
    if not religion_entries:
        return dict(code_to_name)

    preferred_name = str(preferred_subject or "").strip().casefold()
    religion_entry = next(
        (
            entry for entry in religion_entries
            if entry[1].casefold() == preferred_name
        ),
        None,
    )
    if religion_entry is None:
        religion_entry = next(
            (
                entry for entry in religion_entries
                if entry[1] == "Islam and Moral Education"
            ),
            religion_entries[0],
        )

    collapsed = {
        code: name
        for code, name in code_to_name.items()
        if not _is_religion_subject(name)
    }
    collapsed[religion_entry[0]] = religion_entry[1]
    return collapsed


def _subject_picker_label(code, subject, selected, is_fourth_subject=False):
    mark = "✓ " if selected else "☐ "
    if _is_religion_subject(subject):
        label = "Religion"
    else:
        label = "{} {}".format(code, subject)
    if is_fourth_subject:
        label += " (4th Subject)"
    return mark + label


def split_exam_name_and_year(exam_name, stored_year=""):
    name = str(exam_name or "").strip()
    year = str(stored_year or "").strip()
    match = re.match(r"^(.*)-(\d{4})$", name)
    if match:
        name = match.group(1).strip()
        if not year:
            year = match.group(2)
    return name, year


def exam_year(settings, exam_name=""):
    year = str(settings.get("Year", "")).strip()
    if re.fullmatch(r"\d{4}", year):
        return year
    _name, name_year = split_exam_name_and_year(exam_name)
    return name_year


def combine_exam_name_and_year(exam_name, year):
    name = str(exam_name or "").strip()
    year = str(year or "").strip()
    name = re.sub(r"-\d{4}$", "", name).strip()
    if not name:
        return ""
    return "{}-{}".format(name, year) if year else name


def derive_school_shortcut(school_name):
    ignored_words = {"a", "an", "and", "of", "the", "for"}
    words = [
        word
        for word in re.findall(r"[A-Za-z0-9]+", str(school_name or "").strip())
        if word.casefold() not in ignored_words
    ]
    if not words:
        return ""
    return "".join(word[0].upper() for word in words)


def derive_group_shortcut(group_name):
    return str(group_name or "").strip()[:3].upper()


def derive_exam_folder_name(exam_name):
    name = str(exam_name or "").strip()
    name = re.sub(r"-\d{4}$", "", name).strip()
    slug = re.sub(r"[^\w]+", "-", name, flags=re.UNICODE).strip(" -")
    return slug.lower()


def _data_check_item(message, subject_display_names=None):
    complete_prefix = "All data is present in "
    missing_prefix = "Missing workbook for "
    if message.startswith(complete_prefix):
        subject = message[len(complete_prefix):]
        detail = "All required entries are present."
        is_complete = True
    elif message.startswith(missing_prefix):
        subject = message[len(missing_prefix):]
        detail = "Workbook is missing."
        is_complete = False
    elif ": " in message:
        subject, detail = message.split(": ", 1)
        is_complete = False
    else:
        subject = "Data check unavailable"
        detail = message
        is_complete = False
    display_names = subject_display_names or {}
    return _exam_subject_display_name(subject, display_names), detail, is_complete


def load_subject_map(class_name, group=None):
    code_to_name = load_distribution_subject_map(class_name, group)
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
    distribution = get_subject_distribution(class_name, subject)
    components = distribution.get("components", {})
    if (
        str(distribution.get("type", "")).strip().casefold()
        == "continuous assessment"
    ):
        return "CA"
    names = [
        name for name in ("Written", "MCQ", "Practical")
        if components.get(name, 0) > 0
    ]
    return ",".join(names)


def capitalize_mark_column_initials(mark_columns):
    return " | ".join(
        column.strip()[:1].upper() + column.strip()[1:]
        for column in str(mark_columns).split(",")
    )


def setup_subject_configuration(class_name, subject):
    distribution = get_subject_distribution(class_name, subject)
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
    if (
        str(distribution.get("type", "")).strip().casefold()
        == "continuous assessment"
    ):
        return "CA", float(distribution.get("total", 100.0))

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
        self.exam_workspace_open = False
        self.selected_exam_dir = None
        self.calculation_results = {}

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
            "Calculation.Horizontal.TProgressbar",
            background=COLORS["amber"],
            foreground=COLORS["amber"],
            troughcolor="#E8EEF3",
            bordercolor=COLORS["navy"],
            lightcolor="#D9A54A",
            darkcolor="#9A651B",
            thickness=12,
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

        self.nav_container = tk.Frame(self.sidebar, bg=COLORS["navy"])
        self.nav_container.pack(fill="x")
        nav_items = [
            ("manage", "Exam List"),
            ("check", "Exam Details"),
            ("status", "Check Data"),
            ("calculation", "Results"),
        ]
        for key, label in nav_items:
            button = tk.Button(
                self.nav_container,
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
            if key == "manage":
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
        self.show_page("manage")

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

    def set_exam_workspace_open(self, is_open):
        self.exam_workspace_open = is_open
        for key, button in self.nav_buttons.items():
            button.pack_forget()
            if key == "manage" or is_open:
                button.pack(fill="x", padx=12, pady=3)

    def show_page(self, key, exam_path=None):
        self.root.unbind_all("<MouseWheel>")
        self.root.unbind_all("<Button-4>")
        self.root.unbind_all("<Button-5>")
        self.set_nav_active("setup" if key in {"edit", "duplicate"} else key)
        self.current_page = key
        self.clear_content()
        self.create_scrollable_page()
        if key == "check":
            self.show_check()
        elif key == "manage":
            self.show_exam_manager()
        elif key == "setup":
            self.show_setup()
        elif key == "edit":
            self.show_setup(editing=True)
        elif key == "duplicate":
            self.show_setup(
                duplicating=True,
                source_exam_path=exam_path,
            )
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

    def page_header(self, title, subtitle, compact=False):
        header = ttk.Frame(self.content, style="App.TFrame")
        header.pack(
            fill="x",
            padx=28,
            pady=(2, 4) if compact else 10,
        )
        ttk.Label(header, text=title, style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text=subtitle, style="Subtitle.TLabel").pack(
            anchor="w",
            pady=(4, 0) if compact else 10,
        )
        ttk.Separator(self.content).pack(
            fill="x",
            padx=28,
            pady=(4, 4) if compact else 10,
        )

    def create_card(self, parent, title, value, accent):
        column = len(parent.winfo_children())
        parent.grid_columnconfigure(column, weight=1)
        card = tk.Frame(
            parent,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=12,
            pady=8,
        )
        card.grid(row=0, column=column, sticky="nsew", padx=0)
        tk.Frame(card, bg=accent, width=5).pack(side="left", fill="y", padx=8)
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
        ).pack(anchor="w", pady=5)
        return card

    def exam_label(self, exam_path):
        try:
            settings = read_config(exam_path / "settings.json")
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
            settings = read_config(self.selected_exam_dir / "settings.json")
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
                "4th Subjects": "",
                "_Subjects": [],
                "_Excel": [],
                "_Totals": [],
                "_OptionalSubjects": [],
                "_StudentCount": 1,
            }
        return settings, self.selected_exam_dir

    def show_check(self):
        self.page_header(
            "Exam Details",
            "Details for the selected exam.",
            compact=True,
        )
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=(2, 4))

        exam_paths = list_exams()
        if self.selected_exam_dir not in exam_paths:
            self.selected_exam_dir = exam_paths[0] if exam_paths else None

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
        cards.pack(fill="x", pady=6)
        self.create_card(cards, "School", settings["School"], COLORS["teal"])
        self.create_card(cards, "Class", "Class " + settings["Class"], COLORS["navy"])
        self.create_card(cards, "Students", settings["Number of Students"], COLORS["emerald"])

        exam_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        exam_card.pack(fill="x", pady=6)
        tk.Label(
            exam_card,
            text="EXAM INFORMATION",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            padx=16,
            pady=6,
        ).pack(anchor="w")

        details = tk.Frame(exam_card, bg=COLORS["card"], padx=16, pady=4)
        details.pack(fill="x")
        values = [
            ("Exam", settings["Exam"]),
            ("Shift", settings.get("Shift", "")),
            ("Group", settings.get("Group", "")),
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
            ).grid(row=1, column=index, sticky="w", pady=(5, 2))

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
            pady=6,
        ).pack(anchor="w")

        table = tk.Frame(subject_card, bg=COLORS["card"], padx=16, pady=4)
        table.pack(fill="both", expand=True)
        for column, title in enumerate(("Subject", "Mark Columns", "Total")):
            tk.Label(
                table,
                text=title,
                bg="#EDF3F7",
                fg=COLORS["navy"],
                font=("Segoe UI", 9, "bold"),
                padx=8,
                pady=5,
                anchor="w",
            ).grid(row=0, column=column, sticky="ew", padx=10)
            table.grid_columnconfigure(column, weight=1)
        subject_display_names = load_subject_workbook_names(
            settings["Class"],
            settings.get("Group"),
        )
        for row, (subject, columns, total) in enumerate(
            zip(settings["_Subjects"], settings["_Excel"], settings["_Totals"]), 1
        ):
            display_subject = _exam_subject_display_name(
                subject,
                subject_display_names,
            )
            values = (
                display_subject,
                capitalize_mark_column_initials(columns),
                total,
            )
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
                ).grid(row=row, column=column, sticky="ew", padx=10, pady=3)

    def show_exam_manager(self):
        self.page_header(
            "Select an Exam",
            "Choose an active exam to view its details, or create and manage exam workspaces.",
            compact=True,
        )
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=(2, 4))

        toolbar = tk.Frame(body, bg=COLORS["canvas"])
        toolbar.pack(fill="x", pady=(0, 5))
        tk.Label(
            toolbar,
            text="Search exams",
            bg=COLORS["canvas"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            width=12,
            anchor="w",
        ).pack(side="left", padx=(0, 8))
        search_var = tk.StringVar()
        search = ttk.Entry(toolbar, textvariable=search_var, width=32)
        search.pack(side="left", fill="x", expand=True)
        scope_var = tk.StringVar(value="Active")
        ttk.Button(
            toolbar,
            text="Create Exam",
            style="Primary.TButton",
            command=lambda: self.show_page("setup"),
        ).pack(side="right")

        filter_row = tk.Frame(body, bg=COLORS["canvas"])
        filter_row.pack(fill="x", pady=(0, 6))
        tk.Label(
            filter_row,
            text="Show",
            bg=COLORS["canvas"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9, "bold"),
            width=12,
            anchor="w",
        ).pack(side="left", padx=(0, 8))
        scope = ttk.Combobox(
            filter_row,
            textvariable=scope_var,
            values=("Active", "Archived", "All"),
            state="readonly",
            width=12,
        )
        scope.pack(side="left", padx=(0, 12))
        filter_vars = {
            key: tk.StringVar(value="All")
            for key in ("Year", "Class", "Group", "Section", "Shift")
        }
        filter_boxes = {}
        for key in ("Year", "Class", "Group", "Section", "Shift"):
            tk.Label(
                filter_row,
                text=key,
                bg=COLORS["canvas"],
                fg=COLORS["muted"],
                font=("Segoe UI", 8, "bold"),
            ).pack(side="left", padx=(0, 5))
            filter_box = ttk.Combobox(
                filter_row,
                textvariable=filter_vars[key],
                values=("All",),
                state="readonly",
                width=12,
            )
            filter_box.pack(side="left", padx=(0, 12))
            filter_boxes[key] = filter_box

        list_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=12,
            pady=10,
        )
        list_card.pack(fill="both", expand=True)
        list_header = tk.Frame(list_card, bg=COLORS["card"])
        list_header.pack(fill="x", pady=(0, 8))
        tk.Label(
            list_header,
            text="Exam workspaces",
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
        ).pack(side="left")
        tk.Label(
            list_header,
            text="SELECTED marks the current exam. Select a card to switch exams.",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        ).pack(side="left", padx=12)
        count_label = tk.Label(
            list_header,
            text="",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        )
        count_label.pack(side="right")

        cards_frame = tk.Frame(list_card, bg=COLORS["card"])
        cards_frame.pack(fill="both", expand=True)
        visible_cards = []
        selection = {"record": None, "card": None}
        layout_state = {"columns": None}

        def selected_record():
            return selection["record"]

        def update_card_selection(record, card):
            selection["record"] = record
            selection["card"] = card
            for visible_card in visible_cards:
                visible_card.configure(
                    highlightbackground=(
                        COLORS["teal"] if visible_card is card else COLORS["border"]
                    )
                )
            update_action_states()

        def bind_card_events(widget, record, card):
            widget.bind(
                "<Button-1>",
                lambda _event, item=record, frame=card: update_card_selection(
                    item,
                    frame,
                ),
            )
            widget.bind("<Double-1>", lambda _event: open_selected())
            for child in widget.winfo_children():
                bind_card_events(child, record, card)

        def reflow_cards(_event=None):
            width = max(cards_frame.winfo_width(), 320)
            column_count = max(1, min(3, width // 340))
            if layout_state["columns"] == column_count:
                return
            layout_state["columns"] = column_count
            for column in range(3):
                cards_frame.grid_columnconfigure(
                    column,
                    weight=1 if column < column_count else 0,
                )
            for index, card in enumerate(visible_cards):
                card.grid_configure(
                    row=index // column_count,
                    column=index % column_count,
                )

        def open_selected():
            record = selected_record()
            if record is None:
                return
            exam_path, archived = record
            if archived:
                messagebox.showinfo(
                    "Archived Exam",
                    "Restore this exam before opening it.",
                )
                return
            self.selected_exam_dir = exam_path
            self.set_exam_workspace_open(True)
            self.show_page("check")

        def edit_selected():
            record = selected_record()
            if record is not None and not record[1]:
                self.selected_exam_dir = record[0]
                self.set_exam_workspace_open(True)
                self.show_page("edit")

        def duplicate_selected():
            record = selected_record()
            if record is not None and not record[1]:
                self.selected_exam_dir = record[0]
                self.set_exam_workspace_open(True)
                self.show_page("duplicate", exam_path=record[0])

        def archive_or_restore_selected():
            record = selected_record()
            if record is None:
                return
            exam_path, archived = record
            if archived:
                try:
                    restored_path = restore_exam(exam_path)
                except (OSError, ValueError) as error:
                    messagebox.showerror("Restore Exam", str(error))
                    return
                self.selected_exam_dir = restored_path
                scope_var.set("Active")
                messagebox.showinfo(
                    "Exam Restored",
                    "The exam is back in the active exam list.",
                )
            else:
                if not messagebox.askyesno(
                    "Archive Exam",
                    "Archive this exam? Its files and results will be preserved.",
                ):
                    return
                try:
                    archive_exam(exam_path)
                except (OSError, ValueError) as error:
                    messagebox.showerror("Archive Exam", str(error))
                    return
                if (
                    self.selected_exam_dir is not None
                    and self.selected_exam_dir.resolve() == exam_path.resolve()
                ):
                    active_exams = list_exams()
                    self.selected_exam_dir = active_exams[0] if active_exams else None
                    self.set_exam_workspace_open(False)
            refresh()

        def delete_selected():
            record = selected_record()
            if record is None:
                return
            exam_path, archived = record
            try:
                settings = read_config(exam_path / "settings.json")
            except (OSError, ValueError):
                settings = {}
            exam_name = settings.get("Exam", exam_path.name)
            class_name = settings.get("Class", "unknown")
            group = settings.get("Group") or "no group"
            status = "archived" if archived else "active"
            confirmed = messagebox.askyesno(
                "Delete Exam Permanently",
                (
                    "Permanently delete the {} exam '{}' (Class {}, {})?\n\n"
                    "This removes its settings, input workbooks, result sheet, and "
                    "mark sheets. This cannot be undone."
                ).format(status, exam_name, class_name, group),
                default=messagebox.NO,
            )
            if not confirmed:
                return
            try:
                deleted_path = delete_exam(exam_path)
            except (OSError, ValueError) as error:
                messagebox.showerror("Delete Exam", str(error))
                return

            self.calculation_results.pop(str(deleted_path.resolve()), None)
            if (
                self.selected_exam_dir is not None
                and self.selected_exam_dir.resolve() == exam_path.resolve()
            ):
                active_exams = list_exams()
                self.selected_exam_dir = active_exams[0] if active_exams else None
                self.set_exam_workspace_open(False)
            refresh()
            messagebox.showinfo(
                "Exam Deleted",
                "The selected exam and its files were permanently deleted.",
            )

        actions = tk.Frame(list_card, bg=COLORS["card"])
        actions.pack(fill="x", pady=(9, 0))
        open_button = ttk.Button(
            actions,
            text="Open Exam",
            style="Success.TButton",
            command=open_selected,
            state="disabled",
        )
        open_button.pack(side="left")
        edit_button = ttk.Button(
            actions,
            text="Edit",
            command=edit_selected,
            state="disabled",
        )
        edit_button.pack(side="left", padx=(6, 0))
        duplicate_button = ttk.Button(
            actions,
            text="Duplicate",
            command=duplicate_selected,
            state="disabled",
        )
        duplicate_button.pack(side="left", padx=(6, 0))
        archive_button = ttk.Button(
            actions,
            text="Archive",
            command=archive_or_restore_selected,
            state="disabled",
        )
        archive_button.pack(side="right")
        delete_button = ttk.Button(
            actions,
            text="Delete Exam",
            style="Danger.TButton",
            command=delete_selected,
            state="disabled",
        )
        delete_button.pack(side="right", padx=(0, 6))

        def update_action_states(_event=None):
            record = selected_record()
            if record is None:
                open_button.configure(state="disabled")
                edit_button.configure(state="disabled")
                duplicate_button.configure(state="disabled")
                archive_button.configure(state="disabled", text="Archive")
                delete_button.configure(state="disabled")
                return
            archived = record[1]
            state = "disabled" if archived else "normal"
            open_button.configure(state=state)
            edit_button.configure(state=state)
            duplicate_button.configure(state=state)
            archive_button.configure(
                state="normal",
                text="Restore" if archived else "Archive",
            )
            delete_button.configure(state="normal")

        def refresh(*_args):
            previous_record = selected_record()
            preferred_path = (
                previous_record[0].resolve()
                if previous_record is not None
                else (
                    self.selected_exam_dir.resolve()
                    if self.selected_exam_dir is not None
                    else None
                )
            )
            selection["record"] = None
            selection["card"] = None
            visible_cards.clear()
            layout_state["columns"] = None
            for child in cards_frame.winfo_children():
                child.destroy()

            active_exams = list_exams()
            archived_exams = list_archived_exams()
            count_label.configure(
                text="{} active  •  {} archived".format(
                    len(active_exams),
                    len(archived_exams),
                )
            )
            candidates = [
                (path, False) for path in active_exams
            ] + [
                (path, True) for path in archived_exams
            ]
            candidates.sort(
                key=lambda record: record[0].stat().st_mtime,
                reverse=True,
            )

            exam_records = []
            for exam_path, archived in candidates:
                try:
                    settings = read_config(exam_path / "settings.json")
                except (OSError, ValueError):
                    settings = {}
                exam_name = settings.get("Exam", exam_path.name)
                settings["Year"] = exam_year(settings, exam_name)
                exam_records.append({
                    "path": exam_path,
                    "archived": archived,
                    "settings": settings,
                    "exam": exam_name,
                })

            for key, filter_box in filter_boxes.items():
                options = sorted({
                    str(record["settings"].get(key, "")).strip()
                    for record in exam_records
                    if str(record["settings"].get(key, "")).strip()
                })
                values = ("All",) + tuple(options)
                filter_box.configure(values=values)
                if filter_vars[key].get() not in values:
                    filter_vars[key].set("All")

            query = search_var.get().strip().casefold()
            filtered_records = []
            for record in exam_records:
                settings = record["settings"]
                archived = record["archived"]
                if scope_var.get() != "All":
                    if (scope_var.get() == "Archived") != archived:
                        continue
                if any(
                    filter_vars[key].get() != "All"
                    and str(settings.get(key, "")).strip() != filter_vars[key].get()
                    for key in filter_vars
                ):
                    continue
                searchable = " ".join(
                    str(value)
                    for value in (
                        record["path"].name,
                        record["exam"],
                        settings.get("School", ""),
                        settings.get("Class", ""),
                        settings.get("Group", ""),
                        settings.get("Section", ""),
                        settings.get("Shift", ""),
                        settings.get("Year", ""),
                    )
                ).casefold()
                if query and query not in searchable:
                    continue
                filtered_records.append(record)

            visible_paths = {
                record["path"].resolve()
                for record in filtered_records
            }
            if preferred_path not in visible_paths:
                preferred_path = (
                    self.selected_exam_dir.resolve()
                    if self.selected_exam_dir is not None
                    and self.selected_exam_dir.resolve() in visible_paths
                    else None
                )

            for record in filtered_records:
                exam_path = record["path"]
                settings = record["settings"]
                archived = record["archived"]
                result_sheet = exam_path / "result_sheet.xlsx"
                last_calculated = (
                    datetime.fromtimestamp(result_sheet.stat().st_mtime).strftime(
                        "%Y-%m-%d %H:%M"
                    )
                    if result_sheet.is_file()
                    else "Not calculated"
                )
                card = tk.Frame(
                    cards_frame,
                    bg=COLORS["card"],
                    highlightbackground=COLORS["border"],
                    highlightthickness=1,
                    padx=14,
                    pady=12,
                )
                card.grid(
                    row=len(visible_cards),
                    column=0,
                    sticky="nsew",
                    padx=8,
                    pady=8,
                )
                visible_cards.append(card)

                card_header = tk.Frame(card, bg=COLORS["card"])
                card_header.pack(fill="x")
                tk.Label(
                    card_header,
                    text=record["exam"],
                    bg=COLORS["card"],
                    fg=COLORS["navy"],
                    font=("Segoe UI", 11, "bold"),
                    anchor="w",
                    wraplength=300,
                    justify="left",
                ).pack(side="left", fill="x", expand=True)
                is_open_exam = (
                    self.exam_workspace_open
                    and self.selected_exam_dir is not None
                    and self.selected_exam_dir.resolve() == exam_path.resolve()
                )
                if is_open_exam:
                    tk.Label(
                        card_header,
                        text="SELECTED",
                        bg=COLORS["teal"],
                        fg=COLORS["white"],
                        font=("Segoe UI", 7, "bold"),
                        padx=8,
                        pady=4,
                    ).pack(side="right", padx=(8, 0))
                tk.Label(
                    card_header,
                    text="ARCHIVED" if archived else "ACTIVE",
                    bg="#EEF2F6" if archived else "#E8F4EE",
                    fg=COLORS["muted"] if archived else COLORS["emerald"],
                    font=("Segoe UI", 7, "bold"),
                    padx=8,
                    pady=4,
                ).pack(side="right", padx=(8, 0))

                school = settings.get("School", "")
                if school:
                    tk.Label(
                        card,
                        text=school,
                        bg=COLORS["card"],
                        fg=COLORS["muted"],
                        font=("Segoe UI", 8),
                        anchor="w",
                    ).pack(anchor="w", pady=(5, 0))

                details = [
                    "Class {}".format(settings.get("Class", "")),
                    settings.get("Group", ""),
                    "Section {}".format(settings.get("Section", "")),
                    settings.get("Shift", ""),
                ]
                tk.Label(
                    card,
                    text="  |  ".join(value for value in details if value),
                    bg=COLORS["card"],
                    fg=COLORS["text"],
                    font=("Segoe UI", 8),
                    anchor="w",
                    wraplength=340,
                    justify="left",
                ).pack(anchor="w", pady=(8, 4))

                tk.Label(
                    card,
                    text="{} students    |    Last calculated: {}".format(
                        settings.get("Number of Students", "0"),
                        last_calculated,
                    ),
                    bg=COLORS["card"],
                    fg=COLORS["muted"],
                    font=("Segoe UI", 8),
                    anchor="w",
                    wraplength=340,
                    justify="left",
                ).pack(anchor="w", pady=(2, 0))

                record_pair = (exam_path, archived)
                bind_card_events(card, record_pair, card)
                if preferred_path == exam_path.resolve():
                    update_card_selection(record_pair, card)

            if not visible_cards:
                tk.Label(
                    cards_frame,
                    text=(
                        "No exams yet. Create an exam to get started."
                        if not exam_records
                        else "No exams match the current search and filters."
                    ),
                    bg=COLORS["card"],
                    fg=COLORS["muted"],
                    font=("Segoe UI", 10),
                    padx=20,
                    pady=28,
                ).grid(row=0, column=0, sticky="ew", padx=8, pady=8)
            reflow_cards()
            update_action_states()

        cards_frame.bind("<Configure>", reflow_cards)
        scope.bind("<<ComboboxSelected>>", refresh)
        for filter_box in filter_boxes.values():
            filter_box.bind("<<ComboboxSelected>>", refresh)
        search_var.trace_add("write", refresh)
        def clear_filters():
            search_was_empty = not search_var.get()
            scope_var.set("All")
            for filter_var in filter_vars.values():
                filter_var.set("All")
            search_var.set("")
            if search_was_empty:
                refresh()

        ttk.Button(
            filter_row,
            text="Clear Filters",
            command=clear_filters,
        ).pack(side="left", padx=(0, 12))
        refresh()

    def show_setup(
        self,
        editing=False,
        duplicating=False,
        source_exam_path=None,
    ):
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
        existing_settings = {}
        exam_path = None
        if editing or duplicating:
            try:
                if duplicating and source_exam_path is not None:
                    exam_path = source_exam_path
                    existing_settings = read_config(exam_path / "settings.json")
                else:
                    existing_settings, exam_path = self.current_exam()
            except Exception as error:
                messagebox.showerror(title, str(error))
                self.show_page("check")
                return

        if duplicating:
            source_group = existing_settings.get("Group") or "No group"
            subtitle = "Copying {} from Class {} | {} | Section {}. Review the copied setup before creating the new exam.".format(
                existing_settings.get("Exam", exam_path.name),
                existing_settings.get("Class", ""),
                source_group,
                existing_settings.get("Section", ""),
            )
        self.page_header(title, subtitle)
        container = ttk.Frame(self.content, style="App.TFrame")
        container.pack(fill="both", expand=True, padx=28, pady=8)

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
        for column in (1, 3, 9):
            exam_grid.grid_columnconfigure(column, weight=1)
        existing_exam_name, existing_year = split_exam_name_and_year(
            existing_settings.get("Exam", ""),
            existing_settings.get("Year", ""),
        )
        if not existing_year:
            existing_year = str(datetime.now().year)
        labels = [
            ("School", "School name", 0, 0, 4, 20),
            ("School Address", "School address", 0, 5, 4, 20),
            ("Exam", "Exam name", 1, 0, 1, 12),
            ("Shift", "Shift", 1, 2, 1, 9),
            ("Section", "Section", 2, 2, 1, 9),
            ("Number of Students", "Student count", 2, 0, 1, 9),
            ("Year", "Year", 2, 5, 1, 9),
        ]
        for key, label, row, column, columnspan, width in labels:
            tk.Label(
                exam_grid,
                text=label,
                bg=COLORS["card"],
                fg=COLORS["text"],
                font=("Segoe UI", 9),
            ).grid(row=row, column=column, sticky="w", padx=10, pady=5)
            entry = ttk.Entry(exam_grid, width=width)
            if key == "Exam":
                entry.insert(0, existing_exam_name)
            elif key == "Year":
                entry.insert(0, existing_year)
            else:
                entry.insert(0, existing_settings.get(key, ""))
            entry.grid(
                row=row,
                column=column + 1,
                columnspan=columnspan,
                sticky="ew",
                padx=10,
                pady=5,
            )
            fields[key] = entry

        tk.Label(
            exam_grid,
            text="Class",
            bg=COLORS["card"],
            fg=COLORS["text"],
            font=("Segoe UI", 9),
        ).grid(row=1, column=5, sticky="w", padx=10, pady=5)
        class_var = tk.StringVar(value=existing_settings.get("Class", "6"))
        ttk.Combobox(
            exam_grid,
            textvariable=class_var,
            values=("6", "7", "8", "9", "10"),
            state="readonly",
            width=7,
        ).grid(row=1, column=6, sticky="w", padx=10, pady=5)

        tk.Label(
            exam_grid,
            text="Group",
            bg=COLORS["card"],
            fg=COLORS["text"],
            font=("Segoe UI", 9),
        ).grid(row=1, column=7, sticky="w", padx=10, pady=5)
        group_var = tk.StringVar(value=existing_settings.get("Group", ""))
        group_combo = ttk.Combobox(
            exam_grid,
            textvariable=group_var,
            values=(),
            state="disabled",
            width=14,
        )
        group_combo.grid(row=1, column=8, sticky="w", padx=10, pady=5)

        def update_group_options(*_):
            options = group_options(class_var.get())
            group_combo.configure(
                values=options,
                state="readonly" if options else "disabled",
            )
            if not options or group_var.get() not in options:
                group_var.set("")

        individual_component_pass_var = tk.BooleanVar(
            value=existing_settings.get("_RequireIndividualComponentPass", False)
        )
        individual_component_pass_text = (
            "Require individual component pass "
            "(each MCQ, written, or practical component must reach one-third)"
        )
        individual_component_pass_checkbutton = tk.Checkbutton(
            exam_grid,
            text=(
                ("✓ " if individual_component_pass_var.get() else "☐ ")
                + individual_component_pass_text
            ),
            variable=individual_component_pass_var,
            indicatoron=False,
            selectcolor=COLORS["teal"],
            activebackground="#DDEEEF",
            relief="flat",
            anchor="w",
            padx=10,
            pady=8,
            font=("Segoe UI", 9),
            fg=COLORS["text"],
            bg=COLORS["card"],
            activeforeground=COLORS["text"],
        )

        def update_individual_component_pass_label():
            mark = "✓ " if individual_component_pass_var.get() else "☐ "
            individual_component_pass_checkbutton.configure(
                text=mark + individual_component_pass_text
            )

        individual_component_pass_checkbutton.configure(
            command=update_individual_component_pass_label
        )
        individual_component_pass_checkbutton.grid(
            row=3,
            column=0,
            columnspan=10,
            sticky="w",
        )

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
            currently_selected = {
                subject
                for subject, subject_var in subject_check_vars.items()
                if subject_var.get()
            }
            for widget in subject_frame.winfo_children():
                widget.destroy()
            subject_check_vars.clear()
            code_to_name, _ = load_subject_map(class_var.get(), group_var.get())
            subject_display_map = load_subject_display_map(
                class_var.get(),
                group_var.get(),
            )
            fourth_subject_map = load_fourth_subject_map(
                class_var.get(),
                group_var.get(),
            )
            fourth_subjects = set((fourth_subject_map or {}).values())
            preferred_religion = next(
                (
                    subject for subject in currently_selected
                    if _is_religion_subject(subject)
                ),
                None,
            )
            if preferred_religion is None:
                preferred_religion = next(
                    (
                        subject for subject in existing_subjects
                        if _is_religion_subject(subject)
                    ),
                    None,
                )
            code_to_name = _collapse_religion_subjects(
                code_to_name,
                preferred_religion,
            )
            for code in sorted(code_to_name):
                subject = code_to_name[code]
                subject_label = subject_display_map.get(code, subject)
                selected = subject in currently_selected or (
                    (editing or duplicating) and subject in existing_subjects
                )
                subject_var = tk.BooleanVar(value=selected)
                subject_check_vars[subject] = subject_var
                is_fourth_subject = subject in fourth_subjects
                subject_check = tk.Checkbutton(
                    subject_frame,
                    text=_subject_picker_label(
                        code,
                        subject_label,
                        selected,
                        is_fourth_subject,
                    ),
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
                    subject=subject_label,
                    is_fourth_subject=is_fourth_subject,
                ):
                    subject_checkbox.configure(
                        text=_subject_picker_label(
                            code,
                            subject,
                            subject_variable.get(),
                            is_fourth_subject,
                        )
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
                    text=display_subject_name(subject),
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
                    text=capitalize_mark_column_initials(mark_columns),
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
        class_var.trace_add("write", update_group_options)
        group_var.trace_add("write", refresh_subjects)
        update_group_options()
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
                "Year": fields["Year"].get().strip(),
            }
            missing = [label for label, value in required_fields.items() if not value]
            if missing:
                messagebox.showerror(
                    title,
                    "Please complete: " + ", ".join(missing),
                )
                return
            if not re.fullmatch(r"\d{4}", required_fields["Year"]):
                messagebox.showerror(title, "Year must be a four-digit number.")
                return

            required_fields["Exam"] = combine_exam_name_and_year(
                required_fields["Exam"],
                required_fields["Year"],
            )

            group = group_var.get().strip()
            if group_options(class_var.get()) and group not in GROUP_OPTIONS:
                messagebox.showerror(
                    title,
                    "Select Science, Commerce, or Humanities for this class.",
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
                fourth_subject_map = load_fourth_subject_map(
                    class_var.get(),
                    group,
                )
                fourth_subjects = set((fourth_subject_map or {}).values())
                optional_subjects = [
                    subject for subject in subjects
                    if subject in fourth_subjects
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
                "School Address": fields["School Address"].get().strip(),
                "School Shortcut": derive_school_shortcut(required_fields["School"]),
                "Class": class_var.get(),
                "Group": group,
                "Shift": required_fields["Shift"],
                "Section": required_fields["Section"],
                "Exam": required_fields["Exam"],
                "Year": required_fields["Year"],
                "Number of Students": str(student_count),
                "Subjects": "|".join(subjects),
                "Excel": "/".join(mark_columns),
                "Totals": ",".join(totals),
                "4th Subjects": "|".join(optional_subjects),
                "Individual Component Pass Required": (
                    individual_component_pass_var.get()
                ),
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
                    self.set_exam_workspace_open(True)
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
            command=lambda: self.show_page(
                "check" if self.exam_workspace_open else "manage"
            ),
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
        self.page_header(
            "Check Data",
            "Review workbook completeness before calculating exam results.",
            compact=True,
        )
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=(2, 4))
        exam_path = None
        settings = {}
        workbook_names = {}
        try:
            settings, exam_path = self.current_exam()
            workbook_names = load_subject_workbook_names(
                settings["Class"],
                settings.get("Group"),
            )
            messages = entry_status(
                data_dir=exam_path / "data",
                subjects=settings["_Subjects"],
                mark_columns=settings["_Excel"],
                totals=settings["_Totals"],
                student_count=settings["_StudentCount"],
                optional_subjects=settings["_OptionalSubjects"],
                workbook_names=workbook_names,
            )
        except Exception as error:
            messages = [str(error)]

        items = [
            _data_check_item(message, workbook_names)
            for message in messages
        ]
        complete = sum(is_complete for _title, _detail, is_complete in items)
        missing = len(items) - complete
        ready = bool(items) and missing == 0
        status_color = COLORS["emerald"] if ready else COLORS["amber"]

        exam_details = []
        if settings.get("Exam"):
            exam_details.append(settings["Exam"])
        if settings.get("Class"):
            exam_details.append("Class {}".format(settings["Class"]))
        if settings.get("Group"):
            exam_details.append(settings["Group"])
        if settings.get("Section"):
            exam_details.append("Section {}".format(settings["Section"]))
        context = "  •  ".join(exam_details)

        summary = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=12,
            pady=8,
        )
        summary.pack(fill="x", pady=(4, 6))
        tk.Frame(summary, bg=status_color, width=4).pack(
            side="left",
            fill="y",
            padx=(0, 9),
        )
        summary_text = tk.Frame(summary, bg=COLORS["card"])
        summary_text.pack(side="left", fill="both", expand=True)
        tk.Label(
            summary_text,
            text="Ready for calculation" if ready else "Action required",
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")
        summary_detail = (
            "{} checks passed. All exam data is ready.".format(complete)
            if ready
            else "{} of {} checks passed. Resolve the items below before calculating.".format(
                complete,
                len(items),
            )
        )
        if context:
            summary_detail = "{}  •  {}".format(context, summary_detail)
        tk.Label(
            summary_text,
            text=summary_detail,
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=900,
        ).pack(anchor="w", pady=(3, 0))

        list_card = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        list_card.pack(fill="both", expand=True)
        list_header = tk.Frame(list_card, bg=COLORS["card"], padx=14, pady=6)
        list_header.pack(fill="x")
        tk.Label(
            list_header,
            text="Workbook checks",
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")
        tk.Label(
            list_header,
            text="{} items".format(len(items)),
            bg="#EDF3F7",
            fg=COLORS["muted"],
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=3,
        ).pack(side="right")

        checks_grid = tk.Frame(list_card, bg=COLORS["card"], padx=12, pady=2)
        checks_grid.pack(fill="x")
        checks_grid.grid_columnconfigure(0, weight=1, uniform="checks")
        checks_grid.grid_columnconfigure(1, weight=1, uniform="checks")
        for index, (title, detail, is_complete) in enumerate(items):
            accent = COLORS["emerald"] if is_complete else COLORS["amber"]
            status_text = "OK" if is_complete else "FIX"
            column = index % 2
            row = tk.Frame(
                checks_grid,
                bg="#F8FAFC",
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=8,
                pady=5,
            )
            row.grid(
                row=index // 2,
                column=column,
                sticky="ew",
                padx=(0, 5) if column == 0 else (5, 0),
                pady=2,
            )
            indicator = tk.Frame(row, bg=COLORS["card"], width=23, height=23)
            indicator.pack(side="left", padx=(0, 8))
            indicator.pack_propagate(False)
            tk.Label(
                indicator,
                text="✓" if is_complete else "!",
                bg=COLORS["card"],
                fg=accent,
                font=("Segoe UI", 10, "bold"),
            ).pack(expand=True)
            text_frame = tk.Frame(row, bg="#F8FAFC")
            text_frame.pack(side="left", fill="x", expand=True)
            tk.Label(
                text_frame,
                text=title,
                bg="#F8FAFC",
                fg=COLORS["text"],
                font=("Segoe UI", 9, "bold"),
                anchor="w",
            ).pack(anchor="w")
            tk.Label(
                text_frame,
                text=detail,
                bg="#F8FAFC",
                fg=COLORS["muted"],
                font=("Segoe UI", 8),
                anchor="w",
                justify="left",
                wraplength=330,
            ).pack(anchor="w", pady=(3, 0))
            tk.Label(
                row,
                text=status_text,
                bg="#F8FAFC",
                fg=accent,
                font=("Segoe UI", 7, "bold"),
                anchor="e",
            ).pack(side="right", padx=(12, 0))

        actions = ttk.Frame(body, style="App.TFrame")
        actions.pack(fill="x", pady=(8, 0))
        ttk.Button(
            actions,
            text="Refresh Checks",
            command=lambda: self.show_page("status"),
        ).pack(side="left")
        if exam_path is not None:
            ttk.Button(
                actions,
                text="Open Data Folder",
                command=lambda path=exam_path: open_path(path / "data"),
            ).pack(side="right")

    def show_calculation(self):
        self.page_header(
            "Results",
            "Generate the result sheet and individual PDF mark sheets.",
            compact=True,
        )
        body = ttk.Frame(self.content, style="App.TFrame")
        body.pack(fill="both", expand=True, padx=28, pady=(2, 4))

        intro = tk.Frame(
            body,
            bg=COLORS["card"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
            padx=12,
            pady=8,
        )
        intro.pack(fill="x", pady=(4, 6))
        intro_text = tk.Frame(intro, bg=COLORS["card"])
        intro_text.pack(side="left", fill="x", expand=True)
        intro_title = tk.Label(
            intro_text,
            text="Ready to calculate",
            bg=COLORS["card"],
            fg=COLORS["navy"],
            font=("Segoe UI", 11, "bold"),
        )
        intro_title.pack(anchor="w")
        intro_description = tk.Label(
            intro_text,
            text="Check the selected exam's marks first. Results and PDFs are saved inside that exam's folder.",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        )
        intro_description.pack(anchor="w", pady=(2, 0))

        action = tk.Frame(intro, bg=COLORS["card"])
        action.pack(side="right", padx=(12, 0))
        progress_label = tk.Label(
            action,
            text="",
            bg=COLORS["card"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        )
        progress = ttk.Progressbar(
            action,
            mode="determinate",
            length=260,
            style="Calculation.Horizontal.TProgressbar",
        )

        def finish_calculation(info=None, settings=None, exam_path=None, error=None):
            if progress.winfo_exists():
                progress.stop()
                progress.pack_forget()
                button.configure(state="normal")
            if error is not None:
                if progress.winfo_exists():
                    progress_label.pack_forget()
                    messagebox.showerror("Calculation", str(error))
                    show_error(str(error))
                return
            if info is not None and settings is not None and exam_path is not None:
                self.calculation_results[str(exam_path.resolve())] = (info, settings)
                if progress.winfo_exists():
                    progress_label.configure(
                        text="Result Sheet Created Successfully.",
                        fg=COLORS["emerald"],
                    )
                    show_results(info, settings)

        def process_progress_events(events, poll=False):
            try:
                while True:
                    event_type, payload = events.get_nowait()
                    if event_type == "progress":
                        completed, total, stage = payload
                        if progress.winfo_exists():
                            progress.configure(value=completed * 100 / total)
                            if stage == "calculation":
                                text = "Calculating {} of {} students".format(
                                    completed,
                                    total,
                                )
                            else:
                                text = "Creating Mark Sheet {} of {} students".format(
                                    completed,
                                    total,
                                )
                            progress_label.configure(text=text, fg=COLORS["muted"])
                    elif event_type == "done":
                        finish_calculation(*payload)
                        return
                    elif event_type == "error":
                        finish_calculation(error=payload)
                        return
            except queue.Empty:
                pass
            if poll and progress.winfo_exists():
                self.root.after(100, lambda: process_progress_events(events, True))

        def calculate():
            button.configure(state="disabled")
            progress.configure(value=0)
            progress_label.configure(
                text="Preparing calculation...",
                fg=COLORS["muted"],
            )
            progress_label.pack(side="left", padx=(0, 8))
            progress.pack(side="left", padx=10)
            body.update_idletasks()
            events = queue.Queue()

            def run_calculation():
                try:
                    settings, exam_path = self.current_exam()
                    messages = entry_status(
                        data_dir=exam_path / "data",
                        subjects=settings["_Subjects"],
                        mark_columns=settings["_Excel"],
                        totals=settings["_Totals"],
                        student_count=settings["_StudentCount"],
                        optional_subjects=settings["_OptionalSubjects"],
                        workbook_names=load_subject_workbook_names(
                            settings["Class"],
                            settings.get("Group"),
                        ),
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
                        progress_callback=lambda completed, total, stage: events.put(
                            ("progress", (completed, total, stage))
                        ),
                    )
                    events.put(("done", (info, settings, exam_path, None)))
                except Exception as error:
                    events.put(("error", error))

            threading.Thread(target=run_calculation, daemon=True).start()
            process_progress_events(events, True)

        button = ttk.Button(
            action,
            text="Start Calculation",
            style="Primary.TButton",
            command=calculate,
        )
        button.pack(side="right")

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

        def show_empty_state():
            clear_result_area()
            card = tk.Frame(
                result_area,
                bg=COLORS["card"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=20,
                pady=18,
            )
            card.pack(fill="x", pady=10)
            illustration = tk.Canvas(
                card,
                width=110,
                height=86,
                bg=COLORS["card"],
                highlightthickness=0,
            )
            illustration.pack(side="left", padx=(0, 18))
            illustration.create_line(12, 72, 98, 72, fill=COLORS["border"], width=2)
            for x, top, color in (
                (22, 49, COLORS["teal"]),
                (48, 34, COLORS["emerald"]),
                (74, 20, COLORS["amber"]),
            ):
                illustration.create_rectangle(
                    x,
                    top,
                    x + 15,
                    71,
                    fill=color,
                    outline="",
                )
            illustration.create_line(
                17,
                48,
                54,
                31,
                83,
                17,
                fill=COLORS["navy"],
                width=2,
                smooth=True,
            )
            text = tk.Frame(card, bg=COLORS["card"])
            text.pack(side="left", fill="both", expand=True)
            tk.Label(
                text,
                text="Your performance dashboard is ready",
                bg=COLORS["card"],
                fg=COLORS["navy"],
                font=("Segoe UI", 12, "bold"),
            ).pack(anchor="w")
            tk.Label(
                text,
                text="Run a calculation to view pass rates, grade distribution, and the top-performing student.",
                bg=COLORS["card"],
                fg=COLORS["muted"],
                font=("Segoe UI", 9),
                justify="left",
                wraplength=650,
            ).pack(anchor="w", pady=(5, 0))

        def show_results(info, settings):
            clear_result_area()
            intro_title.configure(text="Results already calculated")
            intro_description.configure(
                text="Existing results are shown below. Start Calculation to refresh the result sheet and mark sheets."
            )
            overview = tk.Frame(result_area, bg=COLORS["canvas"])
            overview.pack(fill="x", pady=(0, 4))
            tk.Label(
                overview,
                text="Performance overview",
                bg=COLORS["canvas"],
                fg=COLORS["navy"],
                font=("Segoe UI", 12, "bold"),
            ).pack(anchor="w")
            context = [
                settings.get("Exam", ""),
                "Class {}".format(settings.get("Class", "")),
            ]
            if settings.get("Group"):
                context.append(settings["Group"])
            context.append("{} students".format(info["passed"] + info["failed"]))
            context.append("{} subjects".format(len(settings.get("_Subjects", []))))
            tk.Label(
                overview,
                text="  •  ".join(value for value in context if value),
                bg=COLORS["canvas"],
                fg=COLORS["muted"],
                font=("Segoe UI", 9),
            ).pack(anchor="w", pady=(3, 0))

            cards = tk.Frame(result_area, bg=COLORS["canvas"])
            cards.pack(fill="x", pady=(6, 9))
            metrics = (
                ("Passed", info["passed"], COLORS["emerald"]),
                ("Failed", info["failed"], COLORS["red"]),
                ("Pass Rate", "{:.1f}%".format(info["pass_percentage"]), COLORS["teal"]),
                ("A+", info["gpa_five_count"], COLORS["amber"]),
            )
            for index, (title, value, accent) in enumerate(metrics):
                cards.grid_columnconfigure(index, weight=1, uniform="metrics")
                metric = tk.Frame(
                    cards,
                    bg=COLORS["card"],
                    highlightbackground=COLORS["border"],
                    highlightthickness=1,
                    padx=9,
                    pady=7,
                )
                metric.grid(
                    row=0,
                    column=index,
                    sticky="ew",
                    padx=(0, 4) if index < len(metrics) - 1 else (4, 0),
                )
                tk.Frame(metric, bg=accent, width=3).pack(
                    side="left",
                    fill="y",
                    padx=(0, 8),
                )
                metric_text = tk.Frame(metric, bg=COLORS["card"])
                metric_text.pack(side="left", fill="both", expand=True)
                tk.Label(
                    metric_text,
                    text=title.upper(),
                    bg=COLORS["card"],
                    fg=COLORS["muted"],
                    font=("Segoe UI", 7, "bold"),
                ).pack(anchor="w")
                tk.Label(
                    metric_text,
                    text=str(value),
                    bg=COLORS["card"],
                    fg=COLORS["navy"],
                    font=("Segoe UI", 12, "bold"),
                ).pack(anchor="w", pady=(2, 0))

            charts = tk.Frame(result_area, bg=COLORS["canvas"])
            charts.pack(fill="x", pady=(0, 8))
            charts.grid_columnconfigure(0, weight=1, uniform="charts")
            charts.grid_columnconfigure(1, weight=1, uniform="charts")

            def create_chart_panel(column, title):
                panel = tk.Frame(
                    charts,
                    bg=COLORS["card"],
                    highlightbackground=COLORS["border"],
                    highlightthickness=1,
                    padx=10,
                    pady=8,
                )
                panel.grid(
                    row=0,
                    column=column,
                    sticky="nsew",
                    padx=(0, 6) if column == 0 else (6, 0),
                )
                tk.Label(
                    panel,
                    text=title,
                    bg=COLORS["card"],
                    fg=COLORS["navy"],
                    font=("Segoe UI", 9, "bold"),
                ).pack(anchor="w")
                canvas = tk.Canvas(
                    panel,
                    height=200,
                    bg=COLORS["card"],
                    highlightthickness=0,
                )
                canvas.pack(fill="x", expand=True)
                return canvas

            pass_canvas = create_chart_panel(
                0,
                "Pass rate • Passed vs failed",
            )
            grade_canvas = create_chart_panel(
                1,
                "Grade distribution",
            )

            def draw_pass_chart(_event=None):
                pass_canvas.delete("all")
                width = max(pass_canvas.winfo_width(), 280)
                canvas_height = max(pass_canvas.winfo_height(), 150)
                passed = info["passed"]
                failed = info["failed"]
                total = passed + failed
                left, right = 18, width - 18
                column_width = (right - left) / 3
                label_y = max(12, int(canvas_height * 0.12))
                value_y = label_y + 18
                value_font = max(15, min(24, int(width / 30)))
                metrics = (
                    (
                        "{:.1f}%".format(info["pass_percentage"]),
                        "PASS RATE",
                        COLORS["navy"],
                    ),
                    (str(passed), "PASSED", COLORS["emerald"]),
                    (str(failed), "FAILED", COLORS["red"]),
                )
                for index, (value, label, color) in enumerate(metrics):
                    center = left + column_width * (index + 0.5)
                    pass_canvas.create_text(
                        center,
                        label_y,
                        text=label,
                        anchor="n",
                        fill=COLORS["muted"],
                        font=("Segoe UI", 8, "bold"),
                    )
                    pass_canvas.create_text(
                        center,
                        value_y,
                        text=value,
                        anchor="n",
                        fill=color,
                        font=("Segoe UI", value_font, "bold"),
                    )

                bar_height = max(12, min(18, int(canvas_height * 0.08)))
                bar_top = int(canvas_height * 0.56)
                bar_bottom = bar_top + bar_height
                pass_canvas.create_rectangle(
                    left,
                    bar_top,
                    right,
                    bar_bottom,
                    fill="#E9EEF2",
                    outline="",
                )
                if total:
                    passed_width = (right - left) * passed / total
                    if passed_width:
                        pass_canvas.create_rectangle(
                            left,
                            bar_top,
                            left + passed_width,
                            bar_bottom,
                            fill=COLORS["emerald"],
                            outline="",
                        )
                    if failed:
                        pass_canvas.create_rectangle(
                            left + passed_width,
                            bar_top,
                            right,
                            bar_bottom,
                            fill=COLORS["red"],
                            outline="",
                        )
                pass_canvas.create_text(
                    (left + right) / 2,
                    bar_bottom + 14,
                    text="{} student{}".format(total, "" if total == 1 else "s"),
                    anchor="n",
                    fill=COLORS["text"],
                    font=("Segoe UI", 8),
                )

            def draw_grade_chart(_event=None):
                grade_canvas.delete("all")
                width = max(grade_canvas.winfo_width(), 280)
                canvas_height = max(grade_canvas.winfo_height(), 150)
                grades = ("A+", "A", "A-", "B", "C", "D", "F")
                colors = {
                    "A+": COLORS["emerald"],
                    "A": "#4E9F78",
                    "A-": "#72A77E",
                    "B": "#91AE69",
                    "C": COLORS["amber"],
                    "D": "#D18B43",
                    "F": COLORS["red"],
                }
                distribution = info["grade_distribution"]
                max_count = max(distribution.values(), default=0)
                left, right = 25, width - 12
                top, bottom = 22, canvas_height - 34
                plot_height = bottom - top
                for step in range(4):
                    y = top + plot_height * step / 3
                    grade_canvas.create_line(
                        left,
                        y,
                        right,
                        y,
                        fill="#E9EEF2",
                    )

                slot_width = (right - left) / len(grades)
                bar_width = min(28, slot_width * 0.58)
                for index, grade in enumerate(grades):
                    count = distribution.get(grade, 0)
                    bar_height = (
                        plot_height * count / max_count
                        if max_count
                        else 0
                    )
                    center = left + slot_width * (index + 0.5)
                    if count:
                        count_label = str(count)
                        count_y = max(8, bottom - bar_height - 8)
                        label_half_width = max(10, len(count_label) * 4)
                        grade_canvas.create_rectangle(
                            center - label_half_width,
                            count_y - 6,
                            center + label_half_width,
                            count_y + 6,
                            fill=COLORS["card"],
                            outline="",
                        )
                        grade_canvas.create_rectangle(
                            center - bar_width / 2,
                            bottom - bar_height,
                            center + bar_width / 2,
                            bottom,
                            fill=colors[grade],
                            outline="",
                        )
                        grade_canvas.create_text(
                            center,
                            count_y,
                            text=count_label,
                            fill=COLORS["text"],
                            font=("Segoe UI", 8, "bold"),
                        )
                    grade_canvas.create_text(
                        center,
                        bottom + 16,
                        text=grade,
                        fill=COLORS["muted"],
                        font=("Segoe UI", 8, "bold"),
                    )

            pass_canvas.bind("<Configure>", draw_pass_chart)
            grade_canvas.bind("<Configure>", draw_grade_chart)

            top_card = tk.Frame(
                result_area,
                bg=COLORS["card"],
                highlightbackground=COLORS["border"],
                highlightthickness=1,
                padx=12,
                pady=9,
            )
            top_card.pack(fill="x", pady=(0, 8))
            top_header = tk.Frame(top_card, bg=COLORS["card"])
            top_header.pack(fill="x", pady=(0, 6))
            tk.Label(
                top_header,
                text="Top 3 performers",
                bg=COLORS["card"],
                fg=COLORS["navy"],
                font=("Segoe UI", 10, "bold"),
            ).pack(side="left")
            output_actions = tk.Frame(top_header, bg=COLORS["card"])
            output_actions.pack(side="right")
            ttk.Button(
                output_actions,
                text="Open Result Sheet",
                style="Success.TButton",
                command=lambda: open_path(self.selected_exam_dir / "result_sheet.xlsx"),
            ).pack(side="left", padx=(0, 6))
            ttk.Button(
                output_actions,
                text="Open Mark Sheets",
                command=lambda: open_path(self.selected_exam_dir / "mark_sheets"),
            ).pack(side="left")
            performers = tk.Frame(top_card, bg=COLORS["card"])
            performers.pack(fill="x")
            for index in range(3):
                performers.grid_columnconfigure(index, weight=1, uniform="performers")
            for index, student in enumerate(info["top_students"][:3]):
                performer = tk.Frame(
                    performers,
                    bg="#F8FAFC",
                    highlightbackground=COLORS["border"],
                    highlightthickness=1,
                    padx=9,
                    pady=7,
                )
                performer.grid(
                    row=0,
                    column=index,
                    sticky="ew",
                    padx=(0, 4) if index < 2 else (4, 0),
                )
                tk.Label(
                    performer,
                    text="#{}".format(student["position"]),
                    bg="#F8FAFC",
                    fg=COLORS["teal"] if index == 0 else COLORS["muted"],
                    font=("Segoe UI", 8, "bold"),
                ).pack(anchor="w")
                tk.Label(
                    performer,
                    text=student["name"].title(),
                    bg="#F8FAFC",
                    fg=COLORS["navy"],
                    font=("Segoe UI", 9, "bold"),
                    anchor="w",
                    wraplength=220,
                ).pack(anchor="w", pady=(2, 0))
                tk.Label(
                    performer,
                    text="Roll {}  •  GPA {:.2f}  •  {} marks".format(
                        student["roll"],
                        student["gpa"],
                        student["total_marks"],
                    ),
                    bg="#F8FAFC",
                    fg=COLORS["muted"],
                    font=("Segoe UI", 8),
                    anchor="w",
                ).pack(anchor="w", pady=(2, 0))

        cached_result = None
        if self.selected_exam_dir is not None:
            cache_key = str(self.selected_exam_dir.resolve())
            cached_result = self.calculation_results.get(cache_key)
            if cached_result is None:
                result_sheet_path = self.selected_exam_dir / "result_sheet.xlsx"
                if result_sheet_path.is_file():
                    try:
                        info = load_calculation_summary(result_sheet_path)
                        settings, _ = self.current_exam()
                    except (OSError, ValueError) as error:
                        messagebox.showerror("Saved Results", str(error))
                        show_error(str(error))
                        return
                    cached_result = (info, settings)
                    self.calculation_results[cache_key] = cached_result
        if cached_result is None:
            show_empty_state()
        else:
            show_results(*cached_result)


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
