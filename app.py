import customtkinter as ctk
from tkinter import filedialog, messagebox
import threading
import os
from transformer import (
    read_headers, read_all_rows, transform,
    read_two_column_excel, detect_col_type
)

BRAND_BLUE = "#1E6FDB"
BRAND_DARK = "#1a1a2e"
CARD_BG    = "#f7f9fc"

# ── Question definitions ──────────────────────────────────────────────────────
# Each entry: id, question text, detail text, type ("dropdown"|"radio"), options/values, condition

def build_questions(template_headers, source_options):
    """Return ordered list of questions to ask the user."""
    roles = [detect_col_type(h) for h in template_headers]
    has = lambda r: r in roles

    q = []

    # Multi-owner
    q.append({
        "id": "multi_owner",
        "question": "Does your file have more than one owner per row?",
        "detail":   "For example, a column for Owner 1 and another for Owner 2.",
        "type":     "radio",
        "options":  ["Yes — there are two owner columns", "No — one owner per row"],
        "values":   [True, False],
        "if":       None,
    })

    # Owner 1 name
    if has("first_name") or has("last_name"):
        q.append({
            "id":       "owner1_col",
            "question": "Which column holds the first owner's name?",
            "detail":   "Select the column that has the full name — we'll split it automatically.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })
        q.append({
            "id":       "name_format",
            "question": "How is the name stored in that column?",
            "detail":   "",
            "type":     "radio",
            "options":  ['Last name first  (e.g. "Smith, John")', 'First name first  (e.g. "John Smith")'],
            "values":   ["last_first", "first_last"],
            "if":       None,
        })
        # Owner 2 name — only if multi_owner
        q.append({
            "id":       "owner2_col",
            "question": "Which column holds the second owner's name?",
            "detail":   "This is the column for the co-owner or second owner.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       lambda a: a.get("multi_owner") is True,
        })

    # Unit number
    if has("unit_name") or has("unit_address"):
        q.append({
            "id":       "unit_col",
            "question": "Which column holds the unit number?",
            "detail":   "This is used to build the unit name and address.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })
        q.append({
            "id":       "address_col",
            "question": "Which column holds the street address?",
            "detail":   "This could be the unit address or the owner's personal address — either is fine.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })

    # City / State / Zip (source columns for mailing fallback)
    if has("unit_city"):
        q.append({
            "id":       "city_col",
            "question": "Which column holds the city?",
            "detail":   "Used to identify the association city and owner mailing city.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })
    if has("unit_state"):
        q.append({
            "id":       "state_col",
            "question": "Which column holds the state?",
            "detail":   "",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })
    if has("unit_zip"):
        q.append({
            "id":       "zip_col",
            "question": "Which column holds the zip or postal code?",
            "detail":   "",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })

    # Phone
    if has("phone"):
        q.append({
            "id":       "phone_col",
            "question": "Which column holds the phone number?",
            "detail":   "If your file has a mobile or cell column, it will be used automatically as the first choice.",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })

    # Email
    if has("email"):
        q.append({
            "id":       "email_col",
            "question": "Which column holds the email address?",
            "detail":   "",
            "type":     "dropdown",
            "options":  source_options,
            "if":       None,
        })
        q.append({
            "id":       "split_email",
            "question": "Are multiple emails stored in one cell, separated by a semicolon ( ; )?",
            "detail":   'For example: "john@email.com;jane@email.com"',
            "type":     "radio",
            "options":  ["Yes — split them, one email per owner", "No — each owner has their own cell"],
            "values":   [True, False],
            "if":       None,
        })

    # Generic columns (unknown roles)
    for i, h in enumerate(template_headers):
        if detect_col_type(h) == "generic":
            q.append({
                "id":       f"generic::{h}",
                "question": f'Which column in your file matches\n"{h}"?',
                "detail":   "Select the closest match, or 'Not in my file' to leave it blank.",
                "type":     "dropdown",
                "options":  source_options,
                "if":       None,
            })

    return q


class HOAMapperApp:
    def __init__(self, root):
        self.root = root
        self.root.title("HOA Excel Mapper")
        self.root.geometry("780x640")
        self.root.resizable(False, False)

        self.source_path        = None
        self.source_headers     = []
        self.header_row_index   = 0
        self.template_path      = None
        self.template_headers   = []
        self.questions          = []
        self.answers            = {}           # question id → value
        self.q_index            = 0            # current question index
        self.unit_addr_vars     = {}
        self.config             = {}

        self.show_welcome()

    # ── UI helpers ─────────────────────────────────────────────────────────────

    def _build_preview(self):
        """Return {column_name: 'val1, val2'} from first 2 data rows of source file."""
        preview = {}
        if not self.source_path or not self.source_headers:
            return preview
        try:
            import openpyxl
            wb = openpyxl.load_workbook(self.source_path)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            data_rows = rows[self.header_row_index + 1: self.header_row_index + 4]
            for i, hdr in enumerate(self.source_headers):
                if not hdr:
                    continue
                samples = []
                for row in data_rows:
                    if i < len(row) and row[i]:
                        samples.append(str(row[i]).strip()[:30])
                    if len(samples) == 2:
                        break
                if samples:
                    preview[hdr] = ",  ".join(samples)
        except Exception:
            pass
        return preview

    def clear(self):
        for w in self.root.winfo_children():
            w.destroy()

    def header_frame(self, title, subtitle=""):
        f = ctk.CTkFrame(self.root, fg_color=BRAND_DARK, corner_radius=0)
        f.pack(fill="x")
        ctk.CTkLabel(f, text="HOA Excel Mapper", font=("Helvetica", 13),
                     text_color="#aab4c8").pack(anchor="w", padx=24, pady=(14, 0))
        ctk.CTkLabel(f, text=title, font=("Helvetica", 22, "bold"),
                     text_color="white").pack(anchor="w", padx=24, pady=(2, 0))
        if subtitle:
            ctk.CTkLabel(f, text=subtitle, font=("Helvetica", 13),
                         text_color="#aab4c8").pack(anchor="w", padx=24, pady=(2, 12))
        else:
            ctk.CTkLabel(f, text="", font=("Helvetica", 4)).pack()

    def card(self, parent):
        return ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=12,
                            border_width=1, border_color="#dde3ec")

    def primary_btn(self, parent, text, command, width=200):
        return ctk.CTkButton(parent, text=text, command=command,
                             fg_color=BRAND_BLUE, hover_color="#1558b0",
                             font=("Helvetica", 14, "bold"),
                             height=44, width=width, corner_radius=8)

    def secondary_btn(self, parent, text, command, width=160):
        return ctk.CTkButton(parent, text=text, command=command,
                             fg_color="transparent", border_width=1,
                             border_color="#aab4c8", text_color="#444",
                             hover_color="#e8ecf2", font=("Helvetica", 13),
                             height=40, width=width, corner_radius=8)

    def progress_bar(self, parent, step, total):
        bf = ctk.CTkFrame(parent, fg_color="transparent")
        bf.pack(fill="x", padx=28, pady=(8, 0))
        ctk.CTkLabel(bf, text=f"Step {step} of {total}",
                     font=("Helvetica", 12), text_color="#888").pack(anchor="e")
        bar = ctk.CTkProgressBar(bf, height=6, corner_radius=3,
                                  fg_color="#dde3ec", progress_color=BRAND_BLUE)
        bar.pack(fill="x", pady=(2, 0))
        bar.set(step / total)

    def _total_steps(self):
        # questions + street + unit review (est) + phase2 x2 + generate
        return len(self.questions) + 5

    # ── Screens ────────────────────────────────────────────────────────────────

    def show_welcome(self):
        self.clear()
        self.header_frame("Welcome", "Transform any HOA spreadsheet in minutes")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        ctk.CTkLabel(body, text="", font=("Helvetica", 18)).pack()
        ctk.CTkLabel(body,
                     text="📋  Upload your source spreadsheet\n"
                          "📄  Upload your target template\n"
                          "❓  Answer a few plain-English questions\n"
                          "✅  Download your formatted file instantly",
                     font=("Helvetica", 15), justify="left",
                     text_color="#333").pack(pady=20)
        self.primary_btn(body, "Get Started →", self.show_upload_source, width=220).pack(pady=30)

    # ── Upload source ──────────────────────────────────────────────────────────

    def show_upload_source(self):
        self.clear()
        self.header_frame("Step 1 — Upload Your Source File",
                          "This is the file that contains your data")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=20)
        self._src_label = ctk.CTkLabel(card, text="No file selected",
                                        font=("Helvetica", 13), text_color="#888")
        self._src_label.pack(pady=20)
        self.primary_btn(card, "📂  Browse File", self._browse_source, width=200).pack(pady=(0, 20))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_welcome).pack(side="left")
        self._src_next = self.primary_btn(btn_row, "Next →", self.show_upload_template, width=160)
        self._src_next.pack(side="right")
        self._src_next.configure(state="disabled")

    def _browse_source(self):
        path = filedialog.askopenfilename(
            title="Select your source Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True)):
                non_empty = [c for c in row if c]
                if len(non_empty) >= 3:
                    self.source_headers = [str(c).strip() if c else "" for c in row]
                    self.header_row_index = i
                    break
            self.source_path = path
            self._src_label.configure(text=os.path.basename(path), text_color="#222")
            self._src_next.configure(state="normal")
        except Exception as e:
            messagebox.showerror("Error", f"Could not read file:\n{e}")

    # ── Upload template ────────────────────────────────────────────────────────

    def show_upload_template(self):
        self.clear()
        self.header_frame("Step 2 — Upload Your Template",
                          "This is the file that defines the format you need")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=20)
        self._tpl_label = ctk.CTkLabel(card, text="No file selected",
                                        font=("Helvetica", 13), text_color="#888")
        self._tpl_label.pack(pady=20)
        self.primary_btn(card, "📂  Browse File", self._browse_template, width=200).pack(pady=(0, 20))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_upload_source).pack(side="left")
        self._tpl_next = self.primary_btn(btn_row, "Next →", self._start_questions, width=160)
        self._tpl_next.pack(side="right")
        self._tpl_next.configure(state="disabled")

    def _browse_template(self):
        path = filedialog.askopenfilename(
            title="Select your template Excel file",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if not path:
            return
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
            self.template_headers = [str(c).strip() if c else "" for c in row if c]
            self.template_path = path
            self._tpl_label.configure(
                text=f"{os.path.basename(path)} — {len(self.template_headers)} columns found",
                text_color="#222"
            )
            self._tpl_next.configure(state="normal")
        except Exception as e:
            messagebox.showerror("Error", f"Could not read template:\n{e}")

    def _start_questions(self):
        source_options = ["— Not in my file —"] + [h for h in self.source_headers if h]
        self.questions = build_questions(self.template_headers, source_options)
        self.answers   = {}
        self.q_index   = 0
        self._show_next_question()

    # ── Question wizard ────────────────────────────────────────────────────────

    def _active_questions(self):
        """Return only questions whose condition is met given current answers."""
        return [q for q in self.questions
                if q.get("if") is None or q["if"](self.answers)]

    def _show_next_question(self):
        active = self._active_questions()
        if self.q_index >= len(active):
            self.show_street_entry()
            return
        self._show_question(active[self.q_index])

    def _show_question(self, q):
        self.clear()
        active = self._active_questions()
        step   = self.q_index + 3   # 1=source, 2=template, then questions
        total  = len(active) + 3 + 4

        self.header_frame("Tell Us About Your Data")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        self.progress_bar(body, step, total)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=16)

        ctk.CTkLabel(card, text=q["question"],
                     font=("Helvetica", 15, "bold"), wraplength=660,
                     justify="left").pack(anchor="w", padx=20, pady=(16, 4))
        if q.get("detail"):
            ctk.CTkLabel(card, text=q["detail"],
                         font=("Helvetica", 12), text_color="#666",
                         wraplength=660, justify="left").pack(anchor="w", padx=20, pady=(0, 8))

        answer_var = ctk.StringVar(value=self.answers.get(q["id"], ""))

        if q["type"] == "dropdown":
            opts = q["options"]
            scroll_h = min(len(opts) * 42, 280)
            sf = ctk.CTkScrollableFrame(card, height=scroll_h, fg_color="white",
                                         border_width=1, border_color="#dde3ec",
                                         corner_radius=6)
            sf.pack(fill="x", padx=20, pady=(4, 16))

            current = self.answers.get(q["id"])
            default = str(current) if current else opts[0]
            if answer_var.get() == "":
                answer_var.set(default)

            # Build preview map: column name → first 2 sample values from source
            preview = self._build_preview()

            for opt in opts:
                row_f = ctk.CTkFrame(sf, fg_color="transparent")
                row_f.pack(fill="x", pady=1)
                sample = preview.get(opt, "")
                label = f"{opt}   —   {sample}" if sample else opt
                ctk.CTkRadioButton(row_f, text=label, variable=answer_var,
                                   value=opt, font=("Helvetica", 13),
                                   fg_color=BRAND_BLUE).pack(anchor="w", padx=8, pady=2)

        elif q["type"] == "radio":
            for i, opt in enumerate(q["options"]):
                val = q.get("values", q["options"])[i]
                ctk.CTkRadioButton(card, text=opt, variable=answer_var,
                                   value=str(val),
                                   font=("Helvetica", 13)).pack(anchor="w", padx=24, pady=3)
            ctk.CTkLabel(card, text="").pack(pady=4)

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)

        def go_back():
            if self.q_index > 0:
                self.q_index -= 1
            self._show_next_question()

        def go_next():
            raw = answer_var.get()
            if not raw:
                messagebox.showwarning("Required", "Please make a selection.")
                return
            if q["type"] == "dropdown":
                self.answers[q["id"]] = None if raw == "— Not in my file —" else raw
            elif q["type"] == "radio":
                vals = q.get("values", q["options"])
                str_vals = [str(v) for v in vals]
                idx = str_vals.index(raw) if raw in str_vals else 0
                self.answers[q["id"]] = vals[idx]
            self.q_index += 1
            self._show_next_question()

        self.secondary_btn(btn_row, "← Back", go_back).pack(side="left")
        self.primary_btn(btn_row, "Next →", go_next, width=160).pack(side="right")

    # ── Street entry ───────────────────────────────────────────────────────────

    def show_street_entry(self):
        self.clear()
        active = self._active_questions()
        step   = len(active) + 3
        total  = step + 4

        self.header_frame("Association Streets",
                          "Enter every street name this association's buildings are on")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        self.progress_bar(body, step, total)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=16)
        ctk.CTkLabel(card,
                     text="Add one street name per line (e.g. Swan Street).\n"
                          "Owners whose address is on a different street will be flagged for review.",
                     font=("Helvetica", 13), text_color="#555",
                     justify="left").pack(anchor="w", padx=16, pady=(14, 6))
        self._streets_box = ctk.CTkTextbox(card, height=120, font=("Helvetica", 13))
        self._streets_box.pack(fill="x", padx=16, pady=(0, 14))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", lambda: self._go_back_from_street()).pack(side="left")
        self.primary_btn(btn_row, "Next →", self._process_streets, width=160).pack(side="right")

    def _go_back_from_street(self):
        active = self._active_questions()
        self.q_index = len(active) - 1
        self._show_next_question()

    def _process_streets(self):
        raw = self._streets_box.get("1.0", "end")
        streets = [s.strip().lower() for s in raw.splitlines() if s.strip()]
        self.answers["association_streets"] = streets

        # Scan for off-site owners
        addr_col  = self.answers.get("address_col")
        unit_col  = self.answers.get("unit_col")
        owner_col = self.answers.get("owner1_col")

        headers, data = read_all_rows(self.source_path, self.header_row_index)
        col = {h: i for i, h in enumerate(headers)}

        def gv(row, c):
            idx = col.get(c or "", -1)
            return str(row[idx]).strip() if idx != -1 and idx < len(row) and row[idx] else ""

        flagged = []
        seen = set()
        for row in data:
            if not any(row):
                continue
            unit = gv(row, unit_col).split(".")[0]
            if not unit or unit in seen:
                continue
            seen.add(unit)
            addr = gv(row, addr_col)

            # Skip if address is blank, just a number, or too short to be real
            if not addr or len(addr) < 6 or addr.replace(" ", "").replace(".", "").isdigit():
                continue

            # Only flag if address does NOT contain any association street
            if streets and not any(s in addr.lower() for s in streets):
                flagged.append((unit, gv(row, owner_col), addr))

        if flagged:
            self.show_unit_review(flagged, streets)
        else:
            self.answers["unit_address_overrides"] = {}
            self.show_phase2_ownership()

    # ── Unit review ────────────────────────────────────────────────────────────

    def show_unit_review(self, flagged, streets):
        self.clear()
        active = self._active_questions()
        step   = len(active) + 4
        total  = step + 3

        self.header_frame("Unit Address Review",
                          f"{len(flagged)} owner(s) appear to live off-site — enter their unit address")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        self.progress_bar(body, step, total)

        ctk.CTkLabel(body,
                     text="These owners have an address on a different street. Enter the correct unit address at the association.",
                     font=("Helvetica", 12), text_color="#666",
                     wraplength=720).pack(anchor="w", padx=28, pady=(6, 2))

        scroll = ctk.CTkScrollableFrame(body, fg_color="white")
        scroll.pack(fill="both", expand=True, padx=20, pady=4)

        self._unit_addr_vars = {}
        for unit, owner, owner_addr in flagged:
            row_f = ctk.CTkFrame(scroll, fg_color=CARD_BG, corner_radius=8,
                                  border_width=1, border_color="#dde3ec")
            row_f.pack(fill="x", pady=5, padx=4)
            ctk.CTkLabel(row_f, text=f"Unit {unit}  —  {owner}",
                         font=("Helvetica", 13, "bold")).pack(anchor="w", padx=14, pady=(10, 0))
            ctk.CTkLabel(row_f, text=f"Owner's address: {owner_addr}",
                         font=("Helvetica", 11), text_color="#888").pack(anchor="w", padx=14, pady=(0, 4))
            var = ctk.StringVar()
            self._unit_addr_vars[unit] = var
            ctk.CTkEntry(row_f, textvariable=var,
                         placeholder_text="Enter unit address at the association",
                         font=("Helvetica", 13), height=36).pack(fill="x", padx=14, pady=(0, 10))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_street_entry).pack(side="left")
        self.primary_btn(btn_row, "Next →", self._save_unit_overrides, width=160).pack(side="right")

    def _save_unit_overrides(self):
        self.answers["unit_address_overrides"] = {
            unit: var.get().strip()
            for unit, var in self._unit_addr_vars.items()
            if var.get().strip()
        }
        self.show_phase2_ownership()

    # ── Phase 2 — Ownership % ──────────────────────────────────────────────────

    def show_phase2_ownership(self):
        self.clear()
        active = self._active_questions()
        step   = len(active) + 5
        total  = step + 2

        self.header_frame("Ownership Percentages  (Optional)",
                          "Upload a 2-column Excel: Column A = Unit, Column B = Percentage")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        self.progress_bar(body, step, total)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=20)
        ctk.CTkLabel(card,
                     text="Example:\n  Unit  |  Percentage\n  101   |  0.90\n  102   |  0.86",
                     font=("Courier", 12), text_color="#555",
                     justify="left").pack(anchor="w", padx=16, pady=(12, 8))
        self._pct_label = ctk.CTkLabel(card, text="No file selected — click Skip to leave blank",
                                        font=("Helvetica", 13), text_color="#888")
        self._pct_label.pack(pady=4)
        self.primary_btn(card, "📂  Browse File", self._browse_pct, width=200).pack(pady=(0, 16))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_street_entry).pack(side="left")
        self.secondary_btn(btn_row, "Skip →", self.show_phase2_charges, width=120).pack(side="right", padx=(8, 0))
        self.primary_btn(btn_row, "Next →", self.show_phase2_charges, width=120).pack(side="right")

    def _browse_pct(self):
        path = filedialog.askopenfilename(
            title="Select Ownership % Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            try:
                self.answers["ownership_pct"] = read_two_column_excel(path)
                self._pct_label.configure(
                    text=f"✓ {os.path.basename(path)} — {len(self.answers['ownership_pct'])} units loaded",
                    text_color=BRAND_BLUE)
            except Exception as e:
                messagebox.showerror("Error", str(e))

    # ── Phase 2 — Charges ──────────────────────────────────────────────────────

    def show_phase2_charges(self):
        self.clear()
        active = self._active_questions()
        step   = len(active) + 6
        total  = step + 1

        self.header_frame("Common Charges  (Optional)",
                          "Upload a 2-column Excel: Column A = Unit, Column B = Common Charge Amount")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        self.progress_bar(body, step, total)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=20)
        ctk.CTkLabel(card,
                     text="Example:\n  Unit  |  Common Charge\n  101   |  414.00\n  102   |  395.00",
                     font=("Courier", 12), text_color="#555",
                     justify="left").pack(anchor="w", padx=16, pady=(12, 8))
        self._charge_label = ctk.CTkLabel(card, text="No file selected — click Skip to leave blank",
                                           font=("Helvetica", 13), text_color="#888")
        self._charge_label.pack(pady=4)
        self.primary_btn(card, "📂  Browse File", self._browse_charges, width=200).pack(pady=(0, 16))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_phase2_ownership).pack(side="left")
        self.secondary_btn(btn_row, "Skip →", self.show_generate, width=120).pack(side="right", padx=(8, 0))
        self.primary_btn(btn_row, "Next →", self.show_generate, width=120).pack(side="right")

    def _browse_charges(self):
        path = filedialog.askopenfilename(
            title="Select Common Charges Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            try:
                self.answers["common_charge"] = read_two_column_excel(path)
                self._charge_label.configure(
                    text=f"✓ {os.path.basename(path)} — {len(self.answers['common_charge'])} units loaded",
                    text_color=BRAND_BLUE)
            except Exception as e:
                messagebox.showerror("Error", str(e))

    # ── Generate ───────────────────────────────────────────────────────────────

    def show_generate(self):
        self.clear()
        self.header_frame("Ready to Generate", "Review and create your output file")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)

        card = self.card(body)
        card.pack(fill="x", padx=28, pady=16)

        lines = [
            f"  Source file:      {os.path.basename(self.source_path)}",
            f"  Template file:    {os.path.basename(self.template_path)}",
            f"  Template columns: {len(self.template_headers)}",
            f"  Multi-owner:      {'Yes' if self.answers.get('multi_owner') else 'No'}",
            f"  Ownership %:      {len(self.answers.get('ownership_pct') or {})} units",
            f"  Common charges:   {len(self.answers.get('common_charge') or {})} units",
        ]
        ctk.CTkLabel(card, text="\n".join(lines),
                     font=("Courier", 13), justify="left",
                     text_color="#333").pack(anchor="w", padx=20, pady=16)

        self._status_label = ctk.CTkLabel(body, text="", font=("Helvetica", 13), text_color="#444")
        self._status_label.pack(pady=8)

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x", padx=28, pady=10)
        self.secondary_btn(btn_row, "← Back", self.show_phase2_charges).pack(side="left")
        self._gen_btn = self.primary_btn(btn_row, "⚡  Generate File", self._run_transform, width=200)
        self._gen_btn.pack(side="right")

    def _build_config(self):
        a = self.answers
        # Build column_map (role per template column) and generic_map
        column_map  = {}
        generic_map = {}
        for h in self.template_headers:
            role = detect_col_type(h)
            column_map[h] = role
            if role == "generic":
                src = a.get(f"generic::{h}")
                generic_map[h] = src or ""

        # Also store city/state/zip source cols in generic_map for transformer
        city_tc  = next((h for h in self.template_headers if detect_col_type(h) == "unit_city"),  None)
        state_tc = next((h for h in self.template_headers if detect_col_type(h) == "unit_state"), None)
        zip_tc   = next((h for h in self.template_headers if detect_col_type(h) == "unit_zip"),   None)
        if city_tc:  generic_map[city_tc]  = a.get("city_col",  "")
        if state_tc: generic_map[state_tc] = a.get("state_col", "")
        if zip_tc:   generic_map[zip_tc]   = a.get("zip_col",   "")

        return {
            "header_row":             self.header_row_index,
            "template_headers":       self.template_headers,
            "column_map":             column_map,
            "generic_map":            generic_map,
            "owner1_col":             a.get("owner1_col", ""),
            "owner2_col":             a.get("owner2_col", ""),
            "address_col":            a.get("address_col", ""),
            "unit_col":               a.get("unit_col", ""),
            "phone_col":              a.get("phone_col", ""),
            "email_col":              a.get("email_col", ""),
            "name_format":            a.get("name_format", "last_first"),
            "split_email":            a.get("split_email", False),
            "multi_owner":            a.get("multi_owner", False),
            "association_streets":    a.get("association_streets", []),
            "unit_address_overrides": a.get("unit_address_overrides", {}),
            "ownership_pct":          a.get("ownership_pct", {}),
            "common_charge":          a.get("common_charge", {}),
        }

    def _run_transform(self):
        output_path = filedialog.asksaveasfilename(
            title="Save output as",
            defaultextension=".xlsx",
            filetypes=[("Excel file", "*.xlsx")],
            initialfile="HOA_Output.xlsx"
        )
        if not output_path:
            return

        self._gen_btn.configure(state="disabled", text="Working...")
        self._status_label.configure(text="Processing your file...")
        config = self._build_config()

        def worker():
            try:
                transform(config, self.source_path, output_path)
                self.root.after(0, lambda: self._show_done(output_path))
            except Exception as e:
                self.root.after(0, lambda: [
                    messagebox.showerror("Error", str(e)),
                    self._gen_btn.configure(state="normal", text="⚡  Generate File"),
                    self._status_label.configure(text="")
                ])

        threading.Thread(target=worker, daemon=True).start()

    def _show_done(self, output_path):
        self.clear()
        self.header_frame("Done!", "Your file has been created successfully")
        body = ctk.CTkFrame(self.root, fg_color="white")
        body.pack(fill="both", expand=True)
        ctk.CTkLabel(body, text="✅", font=("Helvetica", 60)).pack(pady=30)
        ctk.CTkLabel(body, text=f"Saved to:\n{output_path}",
                     font=("Helvetica", 13), text_color="#444",
                     wraplength=600, justify="center").pack(pady=8)

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(pady=20)
        self.primary_btn(btn_row, "Convert Another File", self._reset, width=220).pack(side="left", padx=10)
        self.secondary_btn(btn_row, "Open in Finder",
                           lambda: os.system(f'open -R "{output_path}"'), width=180).pack(side="left", padx=10)

    def _reset(self):
        self.__init__(self.root)
        self.show_welcome()
