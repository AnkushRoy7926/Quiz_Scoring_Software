# quiz_scorer.py
# Python 3.x
# Optional audience background: pip install pillow
# Excel export: pip install pandas openpyxl

import tkinter as tk
from tkinter import ttk, messagebox
from tkinter import filedialog as fd
import csv
import json
import re
from datetime import datetime

# Optional: Audience Display background (requires Pillow)
try:
    from PIL import Image, ImageTk  # pip install pillow
    PIL_AVAILABLE = True
except Exception:
    PIL_AVAILABLE = False

APP_TITLE = "School Quiz Scorer"

def _safe_int(s, default=None):
    try:
        return int(str(s).strip())
    except Exception:
        return default

class QuizScorer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1320x860")
        self.minsize(1160, 720)

        # Data model
        # teams: {team_no: {"name": str, "score": int}}
        self.teams = {}
        self.next_team_no = 1

        # Log rows: {time, team_no, team, round, question, delta, total}
        self.log = []

        # Windows/Widgets
        self.presenter_win = None
        self.presenter_tree = None

        self.display_win = None
        self.display_tree = None
        self.display_bg_label = None
        self.display_bg_path = None
        self.display_bg_img = None  # keep ref

        # Excel-like views
        self.excel_tree = None
        self.excel_cols = []
        self.round_summary_tree = None

        # Containers
        self.setup_frame = None
        self.main_frame = None

        self._build_setup_ui()

    # ==================== Setup UI ====================
    def _build_setup_ui(self):
        self.setup_frame = ttk.Frame(self)
        self.setup_frame.pack(fill="both", expand=True, padx=12, pady=12)

        title = ttk.Label(self.setup_frame, text="Setup Teams", font=("Segoe UI", 16, "bold"))
        title.pack(anchor="w", pady=(0, 10))

        row = ttk.Frame(self.setup_frame)
        row.pack(fill="x", pady=6)
        ttk.Label(row, text="Number of teams:").pack(side="left")
        self.team_count_var = tk.IntVar(value=4)
        ttk.Spinbox(row, from_=1, to=64, width=5, textvariable=self.team_count_var).pack(side="left", padx=(8, 0))

        self.names_container = ttk.Frame(self.setup_frame)
        self.names_container.pack(fill="x", pady=8)

        btns = ttk.Frame(self.setup_frame)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Create name fields", command=self._create_name_fields).pack(side="left")
        ttk.Button(btns, text="Start Quiz", command=self._start_quiz).pack(side="left", padx=8)

        self._create_name_fields()

    def _create_name_fields(self):
        for w in self.names_container.winfo_children():
            w.destroy()
        count = max(1, int(self.team_count_var.get()))
        self.name_entries = []
        for i in range(count):
            row = ttk.Frame(self.names_container)
            row.pack(fill="x", pady=3)
            ttk.Label(row, text=f"Team {i+1} name:").pack(side="left")
            e = ttk.Entry(row, width=30)
            e.insert(0, f"Team {i+1}")
            e.pack(side="left", padx=8)
            self.name_entries.append(e)

    def _start_quiz(self):
        names = []
        for e in self.name_entries:
            n = e.get().strip()
            if not n:
                messagebox.showwarning("Missing name", "All teams must have a name.")
                return
            names.append(n)

        # Initialize teams with numbers
        self.teams = {}
        self.next_team_no = 1
        for n in names:
            self.teams[self.next_team_no] = {"name": n, "score": 0}
            self.next_team_no += 1

        self.setup_frame.destroy()
        self._build_main_ui()

    # ==================== Main UI ====================
    def _build_main_ui(self):
        self.main_frame = ttk.Frame(self)
        self.main_frame.pack(fill="both", expand=True)

        # Style polish
        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26)
        style.configure("Heading", font=("Segoe UI", 10, "bold"))

        paned = ttk.Panedwindow(self.main_frame, orient="horizontal")
        paned.pack(fill="both", expand=True, padx=8, pady=8)

        # -------- Left: Scoreboard + Key --------
        left = ttk.Frame(paned)
        paned.add(left, weight=1)

        sb_hdr = ttk.Label(left, text="Scoreboard", font=("Segoe UI", 14, "bold"))
        sb_hdr.pack(anchor="w", pady=(0, 6))

        sb_frame = ttk.Frame(left)
        sb_frame.pack(fill="both", expand=True)

        sb_columns = ("No", "Team", "Score")
        self.score_tree = ttk.Treeview(sb_frame, columns=sb_columns, show="headings", height=10)
        for c, w, anchor in (("No", 60, "center"), ("Team", 220, "w"), ("Score", 90, "e")):
            self.score_tree.heading(c, text=c, command=lambda col=c: self._sort_treeview(self.score_tree, col, False))
            self.score_tree.column(c, width=w, anchor=anchor, stretch=True)
        self.score_tree.pack(side="left", fill="both", expand=True)
        sb_scroll = ttk.Scrollbar(sb_frame, orient="vertical", command=self.score_tree.yview)
        self.score_tree.configure(yscrollcommand=sb_scroll.set)
        sb_scroll.pack(side="right", fill="y")

        key_frame = ttk.LabelFrame(left, text="Team Key (No → Name)")
        key_frame.pack(fill="both", expand=True, pady=(8, 0))
        self.key_tree = ttk.Treeview(key_frame, columns=("No", "Name"), show="headings", height=8)
        self.key_tree.heading("No", text="No", command=lambda: self._sort_treeview(self.key_tree, "No", False))
        self.key_tree.heading("Name", text="Name", command=lambda: self._sort_treeview(self.key_tree, "Name", False))
        self.key_tree.column("No", width=60, anchor="center")
        self.key_tree.column("Name", width=220, anchor="w")
        self.key_tree.pack(fill="both", expand=True, padx=4, pady=4)

        controls = ttk.Frame(left)
        controls.pack(fill="x", pady=6)
        ttk.Button(controls, text="Add Team", command=self._add_team_dialog).pack(side="left")
        ttk.Button(controls, text="Remove Selected", command=self._remove_selected_team).pack(side="left", padx=6)

        filebar = ttk.Frame(left)
        filebar.pack(fill="x", pady=(4, 0))
        ttk.Button(filebar, text="Export Log (CSV)", command=self._export_log_csv).pack(side="left")
        ttk.Button(filebar, text="Export Excel (Matrix)", command=self._export_excel_matrix).pack(side="left", padx=6)
        ttk.Button(filebar, text="Save Session (JSON)", command=self._save_session_json).pack(side="left", padx=6)
        ttk.Button(filebar, text="Load Session (JSON)", command=self._load_session_json).pack(side="left", padx=6)

        # -------- Right: Scoring + Views --------
        right = ttk.Frame(paned)
        paned.add(right, weight=2)

        topbar = ttk.Frame(right)
        topbar.pack(fill="x")
        ttk.Label(topbar, text="Scoring", font=("Segoe UI", 14, "bold")).pack(side="left", pady=(0, 6))
        ttk.Button(topbar, text="Audience Display", command=self._open_score_display).pack(side="right", padx=6)
        ttk.Button(topbar, text="Presenter View", command=self._open_presenter_view).pack(side="right", padx=6)

        sc_frame = ttk.Frame(right)
        sc_frame.pack(fill="x", padx=4, pady=4)

        # Single-team scoring
        ttk.Label(sc_frame, text="Team (No - Name):").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=2)
        self.team_var = tk.StringVar()
        self.team_combo = ttk.Combobox(sc_frame, textvariable=self.team_var, values=self._team_combo_values(), state="readonly", width=32)
        self.team_combo.grid(row=0, column=1, sticky="w", pady=2)
        first = self._first_team_combo_value()
        if first:
            self.team_combo.set(first)

        ttk.Label(sc_frame, text="Round:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=2)
        self.round_var = tk.StringVar(value="1")
        ttk.Entry(sc_frame, textvariable=self.round_var, width=10).grid(row=1, column=1, sticky="w", pady=2)

        ttk.Label(sc_frame, text="Question:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=2)
        self.qs_var = tk.StringVar(value="1")
        ttk.Entry(sc_frame, textvariable=self.qs_var, width=10).grid(row=2, column=1, sticky="w", pady=2)

        ttk.Label(sc_frame, text="Points:").grid(row=3, column=0, sticky="w", padx=(0, 6), pady=2)
        self.points_var = tk.StringVar(value="10")
        ttk.Entry(sc_frame, textvariable=self.points_var, width=10).grid(row=3, column=1, sticky="w", pady=2)

        btn_row = ttk.Frame(sc_frame)
        btn_row.grid(row=4, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Button(btn_row, text="Add Points", command=lambda: self._apply_points_single(+1)).pack(side="left")
        ttk.Button(btn_row, text="Subtract Points", command=lambda: self._apply_points_single(-1)).pack(side="left", padx=6)

        # Batch scoring
        batch = ttk.LabelFrame(right, text="Batch Scoring (by Team Numbers)")
        batch.pack(fill="x", padx=4, pady=8)

        ttk.Label(batch, text="Team Nos (e.g., 1,3,5 or 123 if ≤9 teams):").grid(row=0, column=0, sticky="w", padx=(6, 6), pady=4)
        self.batch_nos_var = tk.StringVar()
        ttk.Entry(batch, textvariable=self.batch_nos_var, width=30).grid(row=0, column=1, sticky="w", pady=4)

        ttk.Label(batch, text="Round:").grid(row=1, column=0, sticky="w", padx=(6, 6), pady=4)
        self.batch_round_var = tk.StringVar(value="1")
        ttk.Entry(batch, textvariable=self.batch_round_var, width=10).grid(row=1, column=1, sticky="w", pady=4)

        ttk.Label(batch, text="Question:").grid(row=2, column=0, sticky="w", padx=(6, 6), pady=4)
        self.batch_qs_var = tk.StringVar(value="1")
        ttk.Entry(batch, textvariable=self.batch_qs_var, width=10).grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(batch, text="Points:").grid(row=3, column=0, sticky="w", padx=(6, 6), pady=4)
        self.batch_points_var = tk.StringVar(value="10")
        ttk.Entry(batch, textvariable=self.batch_points_var, width=10).grid(row=3, column=1, sticky="w", pady=4)

        bbtn = ttk.Frame(batch)
        bbtn.grid(row=4, column=0, columnspan=2, sticky="w", pady=6, padx=6)
        ttk.Button(bbtn, text="Apply to Teams (Add)", command=lambda: self._apply_points_batch(+1)).pack(side="left")
        ttk.Button(bbtn, text="Apply to Teams (Subtract)", command=lambda: self._apply_points_batch(-1)).pack(side="left", padx=6)

        # Round change -> reset Q to 1 (both panels)
        self.round_var.trace_add("write", self._on_any_round_change)
        self.batch_round_var.trace_add("write", self._on_any_round_change)

        # Views notebook: Log, Excel View (all), Round Summary
        book = ttk.Notebook(right)
        book.pack(fill="both", expand=True, padx=4, pady=4)

        # Log tab
        log_tab = ttk.Frame(book)
        book.add(log_tab, text="Log")

        log_hdr = ttk.Frame(log_tab)
        log_hdr.pack(fill="x", pady=(6, 2))
        ttk.Label(log_hdr, text="Log", font=("Segoe UI", 13, "bold")).pack(side="left")
        ttk.Button(log_hdr, text="Copy Selected", command=self._copy_log_selection).pack(side="right", padx=6)

        log_frame = ttk.Frame(log_tab)
        log_frame.pack(fill="both", expand=True)

        log_cols = ("Time", "TeamNo", "Team", "Round", "Question", "Delta", "NewTotal")
        self.log_tree = ttk.Treeview(log_frame, columns=log_cols, show="headings")
        for c, w, anchor in (
            ("Time", 160, "w"),
            ("TeamNo", 70, "center"),
            ("Team", 180, "w"),
            ("Round", 80, "center"),
            ("Question", 90, "center"),
            ("Delta", 90, "e"),
            ("NewTotal", 100, "e"),
        ):
            self.log_tree.heading(c, text=c, command=lambda col=c: self._sort_treeview(self.log_tree, col, False))
            self.log_tree.column(c, width=w, anchor=anchor, stretch=True)
        self.log_tree.pack(side="left", fill="both", expand=True)
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_tree.yview)
        self.log_tree.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")

        # Excel View (all rounds) tab
        excel_tab = ttk.Frame(book)
        book.add(excel_tab, text="Excel View (All)")

        excel_hdr = ttk.Frame(excel_tab)
        excel_hdr.pack(fill="x", pady=(6, 2))
        ttk.Label(excel_hdr, text="Per-Question Matrix (All Rounds)", font=("Segoe UI", 13, "bold")).pack(side="left")
        ttk.Button(excel_hdr, text="Refresh View", command=self._refresh_excel_view).pack(side="right", padx=6)
        ttk.Button(excel_hdr, text="Export Excel (Matrix)", command=self._export_excel_matrix).pack(side="right", padx=6)

        excel_frame = ttk.Frame(excel_tab)
        excel_frame.pack(fill="both", expand=True)

        self.excel_tree = ttk.Treeview(excel_frame, columns=(), show="headings")
        self.excel_tree.pack(side="left", fill="both", expand=True)
        excel_scroll = ttk.Scrollbar(excel_frame, orient="vertical", command=self.excel_tree.yview)
        self.excel_tree.configure(yscrollcommand=excel_scroll.set)
        excel_scroll.pack(side="right", fill="y")

        # Round Summary tab (end-of-round cumulative scores)
        summary_tab = ttk.Frame(book)
        book.add(summary_tab, text="Round Summary")

        sum_hdr = ttk.Frame(summary_tab)
        sum_hdr.pack(fill="x", pady=(6, 2))
        ttk.Label(sum_hdr, text="End-of-Round Scores", font=("Segoe UI", 13, "bold")).pack(side="left")
        ttk.Button(sum_hdr, text="Refresh", command=self._refresh_round_summary).pack(side="right", padx=6)

        sum_frame = ttk.Frame(summary_tab)
        sum_frame.pack(fill="both", expand=True)

        self.round_summary_tree = ttk.Treeview(sum_frame, columns=(), show="headings")
        self.round_summary_tree.pack(side="left", fill="both", expand=True)
        sum_scroll = ttk.Scrollbar(sum_frame, orient="vertical", command=self.round_summary_tree.yview)
        self.round_summary_tree.configure(yscrollcommand=sum_scroll.set)
        sum_scroll.pack(side="right", fill="y")

        # Stripe tables
        self._configure_treeview_stripes(self.log_tree)
        self._configure_treeview_stripes(self.score_tree)
        self._configure_treeview_stripes(self.key_tree)
        self._configure_treeview_stripes(self.excel_tree)
        self._configure_treeview_stripes(self.round_summary_tree)

        # Initial refresh
        self._refresh_all_tables()
        self._refresh_excel_view()
        self._refresh_round_summary()

    # ==================== Helpers: UI data ====================
    def _team_combo_values(self):
        return [f"{no} - {self.teams[no]['name']}" for no in sorted(self.teams.keys())]

    def _first_team_combo_value(self):
        vals = self._team_combo_values()
        return vals[0] if vals else ""

    def _get_selected_team_no_from_combo(self):
        text = self.team_var.get().strip()
        try:
            no = int(text.split("-", 1)[0].strip())
            return no if no in self.teams else None
        except Exception:
            return None

    # ==================== Refresh tables ====================
    def _refresh_all_tables(self):
        self._refresh_scoreboard()
        self._refresh_key_table()

    def _refresh_team_combo(self):
        cur = self.team_var.get()
        vals = self._team_combo_values()
        self.team_combo.configure(values=vals)
        if cur in vals:
            self.team_combo.set(cur)
        elif vals:
            self.team_combo.set(vals[0])
        else:
            self.team_combo.set("")

    def _refresh_scoreboard(self):
        for iid in self.score_tree.get_children():
            self.score_tree.delete(iid)
        rows = sorted(self.teams.items(), key=lambda kv: (-kv[1]["score"], kv[1]["name"].lower()))
        for no, info in rows:
            self.score_tree.insert("", "end", values=(no, info["name"], info["score"]))
        self._apply_stripes(self.score_tree)
        self._refresh_display_if_open()

    def _refresh_key_table(self):
        for iid in self.key_tree.get_children():
            self.key_tree.delete(iid)
        for no in sorted(self.teams.keys()):
            self.key_tree.insert("", "end", values=(no, self.teams[no]["name"]))
        self._apply_stripes(self.key_tree)

    # ==================== Round change -> reset Q ====================
    def _on_any_round_change(self, *_):
        self.qs_var.set("1")
        self.batch_qs_var.set("1")

    # ==================== Team add/remove ====================
    def _add_team_dialog(self):
        top = tk.Toplevel(self)
        top.title("Add Team")
        top.transient(self)
        top.grab_set()

        ttk.Label(top, text="Team name:").pack(padx=10, pady=(10, 4), anchor="w")
        name_var = tk.StringVar()
        e = ttk.Entry(top, textvariable=name_var, width=30)
        e.pack(padx=10, pady=4)
        e.focus_set()

        def do_add():
            name = name_var.get().strip()
            if not name:
                messagebox.showwarning("Empty", "Please enter a team name.", parent=top)
                return
            no = self.next_team_no
            self.next_team_no += 1
            self.teams[no] = {"name": name, "score": 0}
            self._refresh_all_tables()
            self._refresh_team_combo()
            self._refresh_excel_view()
            self._refresh_round_summary()
            top.destroy()

        btns = ttk.Frame(top)
        btns.pack(pady=10)
        ttk.Button(btns, text="Add", command=do_add).pack(side="left")
        ttk.Button(btns, text="Cancel", command=top.destroy).pack(side="left", padx=6)

    def _remove_selected_team(self):
        sel = self.score_tree.selection()
        if not sel:
            messagebox.showinfo("No selection", "Select a team in the scoreboard to remove.")
            return
        vals = self.score_tree.item(sel[0], "values")
        team_no = _safe_int(vals[0])
        if team_no is None or team_no not in self.teams:
            return
        name = self.teams[team_no]["name"]
        if messagebox.askyesno("Confirm", f"Remove team {team_no} - '{name}'?"):
            self.teams.pop(team_no, None)
            self._refresh_all_tables()
            self._refresh_team_combo()
            self._refresh_excel_view()
            self._refresh_round_summary()

    # ==================== Scoring logic ====================
    def _apply_points_single(self, sign):
        team_no = self._get_selected_team_no_from_combo()
        if not team_no:
            messagebox.showwarning("Missing team", "Select a valid team (No - Name).")
            return
        pts = _safe_int(self.points_var.get())
        if pts is None:
            messagebox.showwarning("Invalid points", "Points must be an integer.")
            return
        rnd = self.round_var.get().strip() or "1"
        qs = self.qs_var.get().strip() or "1"

        self._apply_points_to_team_nos([team_no], sign * pts, rnd, qs)
        self._auto_increment_question_fields()

    def _apply_points_batch(self, sign):
        raw = self.batch_nos_var.get().strip()
        if not raw:
            messagebox.showwarning("Missing team numbers", "Enter team numbers, e.g. 1,3,5 or 123 when ≤9 teams.")
            return
        pts = _safe_int(self.batch_points_var.get())
        if pts is None:
            messagebox.showwarning("Invalid points", "Points must be an integer.")
            return
        rnd = (self.batch_round_var.get().strip() or self.round_var.get().strip() or "1")
        qs = (self.batch_qs_var.get().strip() or self.qs_var.get().strip() or "1")

        team_nos = []
        bad = []

        has_only_digits = raw.isdigit()
        max_no = max(self.teams.keys()) if self.teams else 0
        if has_only_digits and max_no <= 9 and ("," not in raw) and (" " not in raw):
            parts = list(raw)
        else:
            parts = [p.strip() for p in raw.replace(" ", "").split(",") if p.strip()]

        for part in parts:
            no = _safe_int(part)
            if no is None or no not in self.teams:
                bad.append(part)
            else:
                if no not in team_nos:
                    team_nos.append(no)

        if not team_nos:
            messagebox.showwarning("No valid teams", "No valid team numbers found.")
            return
        if bad:
            messagebox.showinfo("Ignored", f"Ignored invalid team nos: {', '.join(bad)}")

        self._apply_points_to_team_nos(team_nos, sign * pts, rnd, qs)
        self._auto_increment_question_fields()

    def _apply_points_to_team_nos(self, team_nos, delta, rnd, qs):
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        for no in team_nos:
            self.teams[no]["score"] += delta
            total = self.teams[no]["score"]
            name = self.teams[no]["name"]
            entry = {
                "time": ts,
                "team_no": no,
                "team": name,
                "round": str(rnd),
                "question": str(qs),
                "delta": delta,
                "total": total,
            }
            self.log.append(entry)
            self._insert_log_row(entry)
        self._refresh_scoreboard()
        self._refresh_team_combo()
        self._refresh_presenter_if_open()
        self._refresh_excel_view()
        self._refresh_round_summary()

    def _auto_increment_question_fields(self):
        q = _safe_int(self.qs_var.get())
        if q is not None:
            self.qs_var.set(str(q + 1))
        self.batch_qs_var.set(self.qs_var.get())

    # ==================== Log table ops ====================
    def _insert_log_row(self, r):
        self.log_tree.insert("", "end", values=(r["time"], r["team_no"], r["team"], r["round"], r["question"], r["delta"], r["total"]))
        self._apply_stripes(self.log_tree)

    def _configure_treeview_stripes(self, tree):
        tree.tag_configure("evenrow", background="#f5f7fa")
        tree.tag_configure("oddrow", background="#ffffff")

    def _apply_stripes(self, tree):
        for i, iid in enumerate(tree.get_children()):
            tag = "evenrow" if i % 2 == 0 else "oddrow"
            tree.item(iid, tags=(tag,))

    def _sort_treeview(self, tree, col, reverse):
        try:
            col_index = tree["columns"].index(col)
        except ValueError:
            return
        rows = []
        for iid in tree.get_children(""):
            vals = tree.item(iid, "values")
            v = vals[col_index]
            v_num = _safe_int(v, None)
            sort_key = (0, v_num) if v_num is not None else (1, str(v))
            rows.append((sort_key, iid))
        rows.sort(reverse=reverse)
        for idx, (_, iid) in enumerate(rows):
            tree.move(iid, "", idx)
        tree.heading(col, command=lambda c=col: self._sort_treeview(tree, c, not reverse))
        self._apply_stripes(tree)

    def _copy_log_selection(self):
        sel = self.log_tree.selection()
        if not sel:
            messagebox.showinfo("No selection", "Select one or more log rows to copy.")
            return
        cols = self.log_tree["columns"]
        lines = []
        lines.append("\t".join(cols))
        for iid in sel:
            vals = [str(v) for v in self.log_tree.item(iid, "values")]
            lines.append("\t".join(vals))
        text = "\n".join(lines)
        try:
            self.clipboard_clear()
            self.clipboard_append(text)
            self.update()
            messagebox.showinfo("Copied", "Selected log rows copied to clipboard.")
        except Exception as e:
            messagebox.showerror("Clipboard error", f"Failed to copy:\n{e}")

    # ==================== Excel View (all rounds) ====================
    def _refresh_excel_view(self):
        # Build a matrix: rows are (Round, Q), columns are team names
        team_names = [self.teams[no]["name"] for no in sorted(self.teams.keys())]

        rq_set = set((str(r["round"]), str(r["question"])) for r in self.log)
        if not rq_set:
            rq_list = [("1", "1")]
        else:
            rq_list = sorted(
                list(rq_set),
                key=lambda x: (_safe_int(x[0], 10**9), _safe_int(x[1], 10**9), x[0], x[1])
            )

        # Aggregate deltas
        agg = {}
        for (rnd, qs) in rq_list:
            agg[(rnd, qs)] = {name: 0 for name in team_names}
        for r in self.log:
            rnd, qs, name, delta = str(r["round"]), str(r["question"]), r["team"], int(r["delta"])
            agg.setdefault((rnd, qs), {n: 0 for n in team_names})
            if name not in agg[(rnd, qs)]:
                for key in agg:
                    agg[key].setdefault(name, 0)
                if name not in team_names:
                    team_names.append(name)
            agg[(rnd, qs)][name] += delta

        cols = ["Round", "Q"] + team_names

        if cols != self.excel_cols:
            self.excel_cols = cols
            self.excel_tree.configure(columns=self.excel_cols)
            for c in self.excel_cols:
                self.excel_tree.heading(c, text=c, command=lambda col=c: self._sort_treeview(self.excel_tree, col, False))
                anchor = "center" if c in ("Round", "Q") else "e"
                width = 80 if c in ("Round", "Q") else 120
                self.excel_tree.column(c, width=width, anchor=anchor, stretch=True)

        for iid in self.excel_tree.get_children():
            self.excel_tree.delete(iid)
        for rnd, qs in rq_list:
            row_vals = [rnd, qs] + [agg[(rnd, qs)].get(name, 0) for name in team_names]
            self.excel_tree.insert("", "end", values=row_vals)
        self._apply_stripes(self.excel_tree)

    # ==================== Round Summary (end-of-round cumulative scores) ====================
    def _refresh_round_summary(self):
        # Columns: Round | Team1 | Team2 | ...
        team_names = [self.teams[no]["name"] for no in sorted(self.teams.keys())]
        rounds = sorted({str(r["round"]) for r in self.log} or {"1"}, key=lambda x: _safe_int(x, 10**9))

        # Running totals across rounds
        running = {name: 0 for name in team_names}

        # Per-round deltas
        per_round = {rnd: {name: 0 for name in team_names} for rnd in rounds}
        for r in self.log:
            rnd = str(r["round"])
            name = r["team"]
            delta = int(r["delta"])
            if rnd not in per_round:
                per_round[rnd] = {n: 0 for n in team_names}
            if name not in per_round[rnd]:
                for k in per_round:
                    per_round[k].setdefault(name, 0)
                if name not in running:
                    running[name] = 0
                    team_names.append(name)
            per_round[rnd][name] += delta

        cols = ["Round"] + team_names
        if tuple(cols) != tuple(self.round_summary_tree["columns"]):
            self.round_summary_tree.configure(columns=cols)
            for c in cols:
                self.round_summary_tree.heading(c, text=c, command=lambda col=c: self._sort_treeview(self.round_summary_tree, col, False))
                anchor = "center" if c == "Round" else "e"
                width = 100 if c == "Round" else 120
                self.round_summary_tree.column(c, width=width, anchor=anchor, stretch=True)

        for iid in self.round_summary_tree.get_children():
            self.round_summary_tree.delete(iid)

        for rnd in rounds:
            for name in team_names:
                running[name] += per_round.get(rnd, {}).get(name, 0)
            row_vals = [rnd] + [running.get(name, 0) for name in team_names]
            self.round_summary_tree.insert("", "end", values=row_vals)

        self._apply_stripes(self.round_summary_tree)

    # ==================== Presenter View ====================
    def _open_presenter_view(self):
        if self.presenter_win and tk.Toplevel.winfo_exists(self.presenter_win):
            self.presenter_win.lift()
            return
        self.presenter_win = tk.Toplevel(self)
        self.presenter_win.title("Presenter View")
        self.presenter_win.geometry("1100x600")

        style = ttk.Style(self.presenter_win)
        style.configure("Presenter.Treeview", font=("Segoe UI", 14))
        style.configure("Presenter.Treeview.Heading", font=("Segoe UI Semibold", 16))

        frame = ttk.Frame(self.presenter_win)
        frame.pack(fill="both", expand=True, padx=8, pady=8)

        lbl = ttk.Label(frame, text="Live Log", font=("Segoe UI", 18, "bold"))
        lbl.pack(anchor="w", pady=(0, 8))

        cols = ("Time", "TeamNo", "Team", "Round", "Question", "Delta", "NewTotal")
        self.presenter_tree = ttk.Treeview(frame, columns=cols, show="headings", style="Presenter.Treeview")
        for c, anchor in (
            ("Time", "w"),
            ("TeamNo", "center"),
            ("Team", "w"),
            ("Round", "center"),
            ("Question", "center"),
            ("Delta", "e"),
            ("NewTotal", "e"),
        ):
            self.presenter_tree.heading(c, text=c)
            self.presenter_tree.column(c, anchor=anchor, stretch=True, width=140)
        self.presenter_tree.pack(side="left", fill="both", expand=True)

        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.presenter_tree.yview)
        self.presenter_tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")

        for r in self.log:
            self.presenter_tree.insert("", "end", values=(r["time"], r["team_no"], r["team"], r["round"], r["question"], r["delta"], r["total"]))
        self._configure_treeview_stripes(self.presenter_tree)
        self._apply_stripes(self.presenter_tree)

    def _refresh_presenter_if_open(self):
        if self.presenter_win and tk.Toplevel.winfo_exists(self.presenter_win) and self.presenter_tree:
            for iid in self.presenter_tree.get_children():
                self.presenter_tree.delete(iid)
            for r in self.log:
                self.presenter_tree.insert("", "end", values=(r["time"], r["team_no"], r["team"], r["round"], r["question"], r["delta"], r["total"]))
            self._apply_stripes(self.presenter_tree)

    # ==================== Audience Display (scores over background) ====================
    def _open_score_display(self):
        if self.display_win and tk.Toplevel.winfo_exists(self.display_win):
            self.display_win.lift()
            return

        path = None
        if PIL_AVAILABLE:
            path = fd.askopenfilename(
                title="Choose background image",
                filetypes=[("Image files", "*.png;*.jpg;*.jpeg;*.gif;*.bmp"), ("All files", "*.*")]
            )
        else:
            messagebox.showinfo("Background", "Install Pillow (pip install pillow) to use a background image.")

        self.display_bg_path = path if path else None

        self.display_win = tk.Toplevel(self)
        self.display_win.title("Audience Scoreboard")
        self.display_win.geometry("1200x700")

        if self.display_bg_path and PIL_AVAILABLE:
            self._load_and_apply_display_bg()
            self.display_win.bind("<Configure>", lambda e: self._on_display_resize())

        border = tk.Frame(self.display_win, bg="white", bd=6, relief="solid")
        border.place(relx=0.5, rely=0.5, anchor="center", relwidth=0.82, relheight=0.74)

        inner = ttk.Frame(border)
        inner.pack(fill="both", expand=True, padx=8, pady=8)

        style = ttk.Style(self.display_win)
        style.configure("Display.Treeview", font=("Segoe UI", 18), rowheight=38)
        style.configure("Display.Treeview.Heading", font=("Segoe UI Semibold", 20))

        title = ttk.Label(inner, text="Scores", font=("Segoe UI", 28, "bold"))
        title.pack(pady=(0, 10))

        cols = ("No", "Team", "Score")
        self.display_tree = ttk.Treeview(inner, columns=cols, show="headings", style="Display.Treeview")
        for c, anchor, w in (("No", "center", 100), ("Team", "w", 600), ("Score", "e", 140)):
            self.display_tree.heading(c, text=c)
            self.display_tree.column(c, anchor=anchor, stretch=True, width=w)
        self.display_tree.pack(fill="both", expand=True)

        self._configure_treeview_stripes(self.display_tree)
        self._refresh_display_if_open()

        if PIL_AVAILABLE:
            btnbar = ttk.Frame(inner)
            btnbar.pack(pady=8)
            ttk.Button(btnbar, text="Change Background", command=self._change_display_bg).pack()

    def _load_and_apply_display_bg(self):
        try:
            img = Image.open(self.display_bg_path)
            w = self.display_win.winfo_width() or 1200
            h = self.display_win.winfo_height() or 700
            img = img.resize((w, h), Image.LANCZOS)
            self.display_bg_img = ImageTk.PhotoImage(img)
            if self.display_bg_label is None or not self.display_bg_label.winfo_exists():
                self.display_bg_label = tk.Label(self.display_win, image=self.display_bg_img)
                self.display_bg_label.place(relx=0, rely=0, relwidth=1, relheight=1)
                self.display_bg_label.lower()
            else:
                self.display_bg_label.configure(image=self.display_bg_img)
        except Exception as e:
            messagebox.showerror("Background", f"Failed to load image:\n{e}")
            self.display_bg_label = None
            self.display_bg_img = None

    def _on_display_resize(self):
        if self.display_win and tk.Toplevel.winfo_exists(self.display_win) and self.display_bg_path and PIL_AVAILABLE:
            self._load_and_apply_display_bg()

    def _change_display_bg(self):
        path = fd.askopenfilename(
            title="Choose background image",
            filetypes=[("Image files", "*.png;*.jpg;*.jpeg;*.gif;*.bmp"), ("All files", "*.*")]
        )
        if path:
            self.display_bg_path = path
            self._load_and_apply_display_bg()

    def _refresh_display_if_open(self):
        if self.display_win and tk.Toplevel.winfo_exists(self.display_win) and self.display_tree:
            for iid in self.display_tree.get_children():
                self.display_tree.delete(iid)
            rows = sorted(self.teams.items(), key=lambda kv: (-kv[1]["score"], kv[1]["name"].lower()))
            for no, info in rows:
                self.display_tree.insert("", "end", values=(no, info["name"], info["score"]))
            self._apply_stripes(self.display_tree)

    # ==================== CSV / JSON / Excel ====================
    def _export_log_csv(self):
        if not self.log:
            messagebox.showinfo("Empty log", "No log entries to export.")
            return
        filename = fd.asksaveasfilename(
            title="Export Log to CSV",
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )
        if not filename:
            return
        try:
            with open(filename, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["Time", "TeamNo", "Team", "Round", "Question", "Delta", "NewTotal"])
                for r in self.log:
                    writer.writerow([r["time"], r["team_no"], r["team"], r["round"], r["question"], r["delta"], r["total"]])
            messagebox.showinfo("Exported", f"Log exported to:\n{filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export CSV:\n{e}")

    def _export_excel_matrix(self):
        # Single-sheet export: "All Rounds" with totals row per team and color-banded rounds
        try:
            import pandas as pd
        except Exception:
            messagebox.showerror("Missing dependency", "Install pandas to export Excel:\n\npip install pandas openpyxl")
            return
        try:
            import openpyxl
            from openpyxl.styles import PatternFill
        except Exception:
            messagebox.showerror("Missing dependency", "Install openpyxl for Excel export:\n\npip install openpyxl")
            return

        filename = fd.asksaveasfilename(
            title="Export Excel (All Rounds + Totals)",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All files", "*.*")],
        )
        if not filename:
            return

        # Prepare columns and rows
        team_names = [self.teams[no]["name"] for no in sorted(self.teams.keys())]
        rq_set = set((str(r["round"]), str(r["question"])) for r in self.log)
        rq_list = sorted(list(rq_set), key=lambda x: (_safe_int(x[0], 10**9), _safe_int(x[1], 10**9), x[0], x[1])) if rq_set else [("1", "1")]

        # Aggregate
        agg = {(rnd, qs): {name: 0 for name in team_names} for (rnd, qs) in rq_list}
        totals = {name: 0 for name in team_names}
        for r in self.log:
            key = (str(r["round"]), str(r["question"]))
            name = r["team"]
            delta = int(r["delta"])
            if key not in agg:
                agg[key] = {n: 0 for n in team_names}
            if name not in agg[key]:
                for k in agg:
                    agg[k].setdefault(name, 0)
                if name not in totals:
                    totals[name] = 0
                    team_names.append(name)
            agg[key][name] += delta

        rows_out = []
        for rnd, qs in rq_list:
            row = {"Round": rnd, "Q": qs}
            for name in team_names:
                val = agg[(rnd, qs)].get(name, 0)
                row[name] = val
                totals[name] = totals.get(name, 0) + val
            rows_out.append(row)

        total_row = {"Round": "TOTAL", "Q": ""}
        for name in team_names:
            total_row[name] = totals.get(name, 0)
        rows_out.append(total_row)

        try:
            import pandas as pd
            df = pd.DataFrame(rows_out, columns=["Round", "Q"] + team_names)
            with pd.ExcelWriter(filename, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name="All Rounds", index=False)

                # Color-band rounds
                ws = writer.sheets["All Rounds"]
                max_row = ws.max_row
                max_col = ws.max_column

                palette = ["00FFF2CC", "00E7F3FF", "00FCE4D6", "00E2EFDA"]  # light fills
                color_idx = -1
                current_round = None

                for r in range(2, max_row + 1):  # row 1 is header
                    rv = ws.cell(row=r, column=1).value  # 'Round' column
                    if rv in (None, "TOTAL"):
                        continue
                    if rv != current_round:
                        color_idx = (color_idx + 1) % len(palette)
                        current_round = rv
                    fill = PatternFill(start_color=palette[color_idx], end_color=palette[color_idx], fill_type="solid")
                    for c in range(1, max_col + 1):
                        ws.cell(row=r, column=c).fill = fill

            messagebox.showinfo("Exported", f"Excel exported to:\n{filename}")
        except Exception as e:
            messagebox.showerror("Export failed", f"Could not export Excel:\n{e}")

    def _save_session_json(self):
        filename = fd.asksaveasfilename(
            title="Save Session (JSON)",
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
        )
        if not filename:
            return
        data = {
            "teams": self.teams,
            "next_team_no": self.next_team_no,
            "log": self.log,
        }
        try:
            with open(filename, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("Saved", f"Session saved to:\n{filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save session:\n{e}")

    def _load_session_json(self):
        filename = fd.askopenfilename(
            title="Load Session (JSON)",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")],
        )
        if not filename:
            return
        try:
            with open(filename, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data.get("teams", {}), dict) and all(isinstance(k, str) for k in data["teams"].keys()):
                # migrate old format: name->score
                old = data["teams"]
                self.teams = {}
                self.next_team_no = 1
                for name, score in old.items():
                    self.teams[self.next_team_no] = {"name": name, "score": int(score)}
                    self.next_team_no += 1
            else:
                self.teams = {int(k): v for k, v in data.get("teams", {}).items()}
                self.next_team_no = int(data.get("next_team_no", 1))
            self.log = list(data.get("log", []))
            self._refresh_all_tables()
            self._refresh_team_combo()
            # Rebuild log
            for iid in self.log_tree.get_children():
                self.log_tree.delete(iid)
            for r in self.log:
                self._insert_log_row(r)
            self._refresh_presenter_if_open()
            self._refresh_excel_view()
            self._refresh_round_summary()
            self._refresh_display_if_open()
            messagebox.showinfo("Loaded", f"Session loaded from:\n{filename}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load session:\n{e}")

if __name__ == "__main__":
    app = QuizScorer()
    app.mainloop()
