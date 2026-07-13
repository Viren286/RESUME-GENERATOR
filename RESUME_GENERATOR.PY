import tkinter as tk
from tkinter import messagebox
import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

class ResumeGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Resume Generator")
        self.root.geometry("900x650")
        self.root.configure(bg="#f4f7fb")

        self.personal_df = pd.DataFrame()
        self.school_df = pd.DataFrame()
        self.higher_education_df = pd.DataFrame()
        self.phd_df = pd.DataFrame()
        self.skills_df = pd.DataFrame()
        self.tools_df = pd.DataFrame()
        self.internships_df = pd.DataFrame()
        self.positions_df = pd.DataFrame()
        self.awards_df = pd.DataFrame()
        self.hobbies_df = pd.DataFrame()
        self.projects_df = pd.DataFrame()
        self.links_df = pd.DataFrame()

        self.show_personal_page()

    def clear_window(self):
        for widget in self.root.winfo_children():
            widget.destroy()

    def page_title(self, title):
        tk.Label(
            self.root,
            text=title,
            font=("Arial", 26, "bold"),
            bg="#f4f7fb",
            fg="#1f2937"
        ).pack(pady=20)

    def create_frame(self):
        frame = tk.Frame(self.root, bg="white", padx=30, pady=25)
        frame.pack(pady=10)
        return frame

    def create_entry(self, parent, label_text, row, column=0, width=35):
        tk.Label(
            parent,
            text=label_text,
            font=("Arial", 11, "bold"),
            bg="white",
            fg="#374151"
        ).grid(row=row, column=column, sticky="w", pady=8, padx=8)

        entry = tk.Entry(parent, width=width, font=("Arial", 11))
        entry.grid(row=row, column=column + 1, pady=8, padx=8)
        return entry

    def next_button(self, command):
        tk.Button(
            self.root,
            text="Next",
            command=command,
            font=("Arial", 12, "bold"),
            bg="#2563eb",
            fg="white",
            padx=30,
            pady=8,
            relief="flat"
        ).pack(pady=20)

    def show_personal_page(self):
        self.clear_window()
        self.page_title("Resume Generator")

        frame = self.create_frame()

        self.name_entry = self.create_entry(frame, "Name", 0)
        self.email_entry = self.create_entry(frame, "Email", 1)
        self.phone_entry = self.create_entry(frame, "Phone Number", 2)

        tk.Label(frame, text="Date of Birth", font=("Arial", 11, "bold"),
                 bg="white", fg="#374151").grid(row=3, column=0, sticky="w", pady=8, padx=8)

        dob_frame = tk.Frame(frame, bg="white")
        dob_frame.grid(row=3, column=1, sticky="w", pady=8)

        self.date_entry = tk.Entry(dob_frame, width=8, font=("Arial", 11))
        self.date_entry.grid(row=0, column=0, padx=4)
        tk.Label(dob_frame, text="Date", bg="white").grid(row=1, column=0)

        self.month_entry = tk.Entry(dob_frame, width=8, font=("Arial", 11))
        self.month_entry.grid(row=0, column=1, padx=4)
        tk.Label(dob_frame, text="Month", bg="white").grid(row=1, column=1)

        self.year_entry = tk.Entry(dob_frame, width=8, font=("Arial", 11))
        self.year_entry.grid(row=0, column=2, padx=4)
        tk.Label(dob_frame, text="Year", bg="white").grid(row=1, column=2)

        self.address_entry = self.create_entry(frame, "Address", 4)

        self.next_button(self.save_personal_data)

    def save_personal_data(self):
        values = [
            self.name_entry.get(),
            self.email_entry.get(),
            self.phone_entry.get(),
            self.date_entry.get(),
            self.month_entry.get(),
            self.year_entry.get(),
            self.address_entry.get()
        ]

        if any(value.strip() == "" for value in values):
            messagebox.showerror("Error", "All personal details are compulsory.")
            return

        self.personal_df = pd.DataFrame([{
            "Name": self.name_entry.get(),
            "Email": self.email_entry.get(),
            "Phone Number": self.phone_entry.get(),
            "Date": self.date_entry.get(),
            "Month": self.month_entry.get(),
            "Year": self.year_entry.get(),
            "Address": self.address_entry.get()
        }])

        self.show_education_page()

    def show_education_page(self):
        self.clear_window()
        self.page_title("School Education Details")

        frame = self.create_frame()

        tk.Label(frame, text="Class 10th", font=("Arial", 15, "bold"),
                bg="white", fg="#111827").grid(row=0, column=0, columnspan=4, pady=10)

        self.class10_year = self.create_entry(frame, "Year of Passing", 1)
        self.class10_school = self.create_entry(frame, "School", 2)
        self.class10_board = self.create_entry(frame, "Board", 3)
        self.class10_percentage = self.create_entry(frame, "Percentage", 4)

        tk.Label(frame, text="Class 12th (Optional)", font=("Arial", 15, "bold"),
                bg="white", fg="#111827").grid(row=5, column=0, columnspan=4, pady=10)

        self.class12_year = self.create_entry(frame, "Year of Passing", 6)
        self.class12_school = self.create_entry(frame, "School", 7)
        self.class12_board = self.create_entry(frame, "Board", 8)
        self.class12_percentage = self.create_entry(frame, "Percentage", 9)

        self.next_button(self.save_school_data)


    def save_school_data(self):
        if (
            self.class10_year.get().strip() == "" or
            self.class10_school.get().strip() == "" or
            self.class10_board.get().strip() == "" or
            self.class10_percentage.get().strip() == ""
        ):
            messagebox.showerror("Error", "Class 10th details are compulsory.")
            return

        school_data = [{
            "Class": "10th",
            "Year of Passing": self.class10_year.get(),
            "School": self.class10_school.get(),
            "Board": self.class10_board.get(),
            "Percentage": self.class10_percentage.get()
        }]

        if any([
            self.class12_year.get().strip(),
            self.class12_school.get().strip(),
            self.class12_board.get().strip(),
            self.class12_percentage.get().strip()
        ]):
            school_data.append({
                "Class": "12th",
                "Year of Passing": self.class12_year.get(),
                "School": self.class12_school.get(),
                "Board": self.class12_board.get(),
                "Percentage": self.class12_percentage.get()
            })

        self.school_df = pd.DataFrame(school_data)

        self.show_higher_education_page()


    def show_higher_education_page(self):
        self.clear_window()
        self.page_title("Higher Education Details")

        container = tk.Frame(self.root, bg="#f4f7fb")
        container.pack(fill="both", expand=True)

        canvas = tk.Canvas(container, bg="#f4f7fb", highlightthickness=0)
        scrollbar = tk.Scrollbar(container, orient="vertical", command=canvas.yview)

        frame = tk.Frame(canvas, bg="white", padx=30, pady=25)

        frame.bind(
            "<Configure>",
            lambda event: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.btech_entries = self.degree_fields(frame, "BTech", 0)
        self.mtech_entries = self.degree_fields(frame, "MTech", 6)
        self.phd_entries = self.degree_fields(frame, "PhD", 12)

        tk.Button(
            self.root,
            text="Next",
            command=self.save_higher_education_data,
            font=("Arial", 12, "bold"),
            bg="#2563eb",
            fg="white",
            padx=30,
            pady=8,
            relief="flat"
        ).pack(pady=10)


    def degree_fields(self, frame, degree, start_row):
        if degree == "BTech":
            heading_text = "BTech"
        else:
            heading_text = f"{degree} (Optional)"

        tk.Label(frame, text=heading_text, font=("Arial", 14, "bold"),
                bg="white", fg="#2563eb").grid(row=start_row, column=0, columnspan=2, sticky="w", pady=10)

        institution = self.create_entry(frame, "Institution Name", start_row + 1)
        specialization = self.create_entry(frame, "Specialization", start_row + 2)
        passing_year = self.create_entry(frame, "Year of Passing", start_row + 3)
        gpa = self.create_entry(frame, "GPA", start_row + 4)
        gpa_out_of = self.create_entry(frame, "GPA is out of", start_row + 5)

        return {
            "Degree": degree,
            "Institution Name": institution,
            "Specialization": specialization,
            "Year of Passing": passing_year,
            "GPA": gpa,
            "GPA is out of": gpa_out_of
        }


    def save_higher_education_data(self):
        higher_data = []
        phd_data = []

        for entries in [self.btech_entries, self.mtech_entries]:
            if any(entries[key].get().strip() for key in entries if key != "Degree"):
                higher_data.append({
                    "Degree": entries["Degree"],
                    "Institution Name": entries["Institution Name"].get(),
                    "Specialization": entries["Specialization"].get(),
                    "Year of Passing": entries["Year of Passing"].get(),
                    "GPA": entries["GPA"].get(),
                    "GPA is out of": entries["GPA is out of"].get()
                })

        if any(self.phd_entries[key].get().strip() for key in self.phd_entries if key != "Degree"):
            phd_data.append({
                "Degree": "PhD",
                "Institution Name": self.phd_entries["Institution Name"].get(),
                "Specialization": self.phd_entries["Specialization"].get(),
                "Year of Passing": self.phd_entries["Year of Passing"].get(),
                "GPA": self.phd_entries["GPA"].get(),
                "GPA is out of": self.phd_entries["GPA is out of"].get()
            })

        self.higher_education_df = pd.DataFrame(higher_data)
        self.phd_df = pd.DataFrame(phd_data)

        self.show_skills_tools_page()

    def show_skills_tools_page(self):
        self.clear_window()
        self.page_title("Skills and Tools")

        frame = self.create_frame()

        tk.Button(frame, text="Add Skill", command=self.add_skill_popup,
                  font=("Arial", 12, "bold"), bg="#10b981", fg="white",
                  padx=20, pady=8, relief="flat").pack(pady=15)

        tk.Button(frame, text="Add Tool Known", command=self.add_tool_popup,
                  font=("Arial", 12, "bold"), bg="#0ea5e9", fg="white",
                  padx=20, pady=8, relief="flat").pack(pady=15)

        self.skills_label = tk.Label(frame, text="Skills Added: 0", bg="white", font=("Arial", 12))
        self.skills_label.pack(pady=5)

        self.tools_label = tk.Label(frame, text="Tools Added: 0", bg="white", font=("Arial", 12))
        self.tools_label.pack(pady=5)

        self.next_button(self.show_experience_page)

    def add_skill_popup(self):
        self.single_input_popup("Add Skill", "Skill", self.save_skill)

    def add_tool_popup(self):
        self.single_input_popup("Add Tool", "Tool", self.save_tool)

    def single_input_popup(self, title, label, save_command):
        popup = tk.Toplevel(self.root)
        popup.title(title)
        popup.geometry("350x180")
        popup.configure(bg="#f4f7fb")

        tk.Label(popup, text=label, font=("Arial", 12, "bold"),
                 bg="#f4f7fb").pack(pady=10)

        entry = tk.Entry(popup, width=30, font=("Arial", 12))
        entry.pack(pady=10)

        tk.Button(
            popup,
            text="Add",
            command=lambda: save_command(entry.get(), popup),
            bg="#2563eb",
            fg="white",
            font=("Arial", 11, "bold"),
            relief="flat",
            padx=20
        ).pack(pady=10)

    def save_skill(self, skill, popup):
        if skill.strip():
            self.skills_df = pd.concat(
                [self.skills_df, pd.DataFrame([{"Skill": skill}])],
                ignore_index=True
            )
            self.skills_label.config(text=f"Skills Added: {len(self.skills_df)}")
            popup.destroy()

    def save_tool(self, tool, popup):
        if tool.strip():
            self.tools_df = pd.concat(
                [self.tools_df, pd.DataFrame([{"Tool Known": tool}])],
                ignore_index=True
            )
            self.tools_label.config(text=f"Tools Added: {len(self.tools_df)}")
            popup.destroy()

    def show_experience_page(self):
        self.clear_window()
        self.page_title("Experience and Activities")

        frame = self.create_frame()

        buttons = [
            ("Add Internship", self.add_internship_popup),
            ("Add Position and Responsibility", self.add_position_popup),
            ("Add Award and Achievement", self.add_award_popup),
            ("Add Interest or Hobby", self.add_hobby_popup)
        ]

        for text, command in buttons:
            tk.Button(frame, text=text, command=command,
                      font=("Arial", 12, "bold"), bg="#7c3aed", fg="white",
                      padx=20, pady=8, relief="flat").pack(pady=10)

        self.next_button(self.show_projects_page)

    def add_internship_popup(self):
        fields = ["Organization", "Role", "Start Month", "Start Year", "End Month", "End Year"]
        self.multi_input_popup("Add Internship", fields, self.save_internship)

    def add_position_popup(self):
        fields = ["Position", "Organization", "Responsibility"]
        self.multi_input_popup("Add Position and Responsibility", fields, self.save_position)

    def add_award_popup(self):
        fields = ["Award / Achievement"]
        self.multi_input_popup("Add Award and Achievement", fields, self.save_award)

    def add_hobby_popup(self):
        fields = ["Interest / Hobby"]
        self.multi_input_popup("Add Interest or Hobby", fields, self.save_hobby)

    def multi_input_popup(self, title, fields, save_command):
        popup = tk.Toplevel(self.root)
        popup.title(title)
        popup.geometry("500x450")
        popup.configure(bg="#f4f7fb")

        entries = {}

        for field in fields:
            tk.Label(popup, text=field, font=("Arial", 11, "bold"),
                     bg="#f4f7fb").pack(pady=5)
            entry = tk.Entry(popup, width=40, font=("Arial", 11))
            entry.pack(pady=3)
            entries[field] = entry

        tk.Button(
            popup,
            text="Add Details",
            command=lambda: save_command(entries, popup),
            bg="#2563eb",
            fg="white",
            font=("Arial", 11, "bold"),
            relief="flat",
            padx=20,
            pady=6
        ).pack(pady=15)

    def save_internship(self, entries, popup):
        data = {field: entry.get() for field, entry in entries.items()}
        self.internships_df = pd.concat(
            [self.internships_df, pd.DataFrame([data])],
            ignore_index=True
        )
        popup.destroy()

    def save_position(self, entries, popup):
        data = {field: entry.get() for field, entry in entries.items()}
        self.positions_df = pd.concat(
            [self.positions_df, pd.DataFrame([data])],
            ignore_index=True
        )
        popup.destroy()

    def save_award(self, entries, popup):
        data = {field: entry.get() for field, entry in entries.items()}
        self.awards_df = pd.concat(
            [self.awards_df, pd.DataFrame([data])],
            ignore_index=True
        )
        popup.destroy()

    def save_hobby(self, entries, popup):
        data = {field: entry.get() for field, entry in entries.items()}
        self.hobbies_df = pd.concat(
            [self.hobbies_df, pd.DataFrame([data])],
            ignore_index=True
        )
        popup.destroy()

    def show_projects_page(self):
        self.clear_window()
        self.page_title("Projects")

        frame = self.create_frame()

        tk.Button(
            frame,
            text="Add Project",
            command=self.add_project_popup,
            font=("Arial", 12, "bold"),
            bg="#f97316",
            fg="white",
            padx=25,
            pady=8,
            relief="flat"
        ).pack(pady=20)

        self.next_button(self.show_links_page)

    def add_project_popup(self):
        fields = ["Project Name", "Project Details", "Respective Links"]
        self.multi_input_popup("Add Project", fields, self.save_project)

    def save_project(self, entries, popup):
        data = {field: entry.get() for field, entry in entries.items()}
        self.projects_df = pd.concat(
            [self.projects_df, pd.DataFrame([data])],
            ignore_index=True
        )
        popup.destroy()

    def show_links_page(self):
        self.clear_window()
        self.page_title("Social Links")

        frame = self.create_frame()

        self.linkedin_entry = self.create_entry(frame, "LinkedIn", 0)
        self.github_entry = self.create_entry(frame, "GitHub", 1)

        tk.Button(
            self.root,
            text="Finish and Print DataFrames",
            command=self.finish,
            font=("Arial", 12, "bold"),
            bg="#16a34a",
            fg="white",
            padx=30,
            pady=8,
            relief="flat"
        ).pack(pady=20)

    def finish(self):
        self.links_df = pd.DataFrame([{
            "LinkedIn": self.linkedin_entry.get(),
            "GitHub": self.github_entry.get()
        }])

        print("\nPersonal Details DataFrame")
        print(self.personal_df)

        print("\nSchool Education DataFrame")
        print(self.school_df)

        print("\nBTech and MTech DataFrame")
        print(self.higher_education_df)

        print("\nPhD DataFrame")
        print(self.phd_df)

        print("\nSkills DataFrame")
        print(self.skills_df)

        print("\nTools Known DataFrame")
        print(self.tools_df)

        print("\nInternships DataFrame")
        print(self.internships_df)

        print("\nPositions and Responsibilities DataFrame")
        print(self.positions_df)

        print("\nAwards and Achievements DataFrame")
        print(self.awards_df)

        print("\nInterests and Hobbies DataFrame")
        print(self.hobbies_df)

        print("\nProjects DataFrame")
        print(self.projects_df)

        print("\nLinkedIn and GitHub DataFrame")
        print(self.links_df)

        messagebox.showinfo("Success", "All dataframes have been printed in the console.")


def _rgb(hex_color):
    """Convert a 6-char hex string to (r, g, b) ints."""
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
 
 
def _shade_cell(cell, hex_color):
    """Apply a background fill to a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color.lstrip("#"))
    tcPr.append(shd)
 
 
def _add_bottom_border(para, hex_color, size="10"):
    """Draw a horizontal rule below a paragraph (used for section headings)."""
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    size)
    bot.set(qn("w:space"), "3")
    bot.set(qn("w:color"), hex_color.lstrip("#"))
    pBdr.append(bot)
    pPr.append(pBdr)
 
 
# ── Reusable building blocks ───────────────────────────────────────────────────
 
def _section_heading(doc, text, accent="1E3A8A"):
    """
    Bold, uppercase, accent-coloured heading with a ruled bottom border.
    Used for every resume section title.
    """
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(13)
    para.paragraph_format.space_after  = Pt(3)
    _add_bottom_border(para, accent, size="10")
 
    run = para.add_run(text.upper())
    run.bold       = True
    run.font.size  = Pt(11)
    run.font.name  = "Calibri"
    run.font.color.rgb = RGBColor(*_rgb(accent))
    return para
 
 
def _build_table(doc, headers, rows, hdr_bg="1E3A8A", hdr_fg="FFFFFF", alt_bg="EFF6FF"):
    """
    Render a styled table with a coloured header row and alternating row shading.
    Empty cells are skipped gracefully.
    """
    if not rows:
        return
 
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.style = "Table Grid"
 
    # Header row
    for ci, label in enumerate(headers):
        cell = tbl.rows[0].cells[ci]
        _shade_cell(cell, hdr_bg)
        p   = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after  = Pt(3)
        run = p.add_run(label)
        run.bold = True
        run.font.size  = Pt(9.5)
        run.font.name  = "Calibri"
        run.font.color.rgb = RGBColor(*_rgb(hdr_fg))
 
    # Data rows with alternating shading
    for ri, row_vals in enumerate(rows):
        for ci, val in enumerate(row_vals):
            cell = tbl.rows[ri + 1].cells[ci]
            if ri % 2 == 0:
                _shade_cell(cell, alt_bg)
            p   = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after  = Pt(3)
            run = p.add_run(str(val) if val is not None else "")
            run.font.size = Pt(9.5)
            run.font.name = "Calibri"
 
    doc.add_paragraph()   # breathing room after every table
 
 
def _two_col_list(doc, left_title, left_items, right_title, right_items, accent="1E3A8A"):
    """
    Render two bullet lists side by side (Skills | Tools) inside a borderless table.
    """
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
 
    def _populate(cell, title, items):
        _shade_cell(cell, "F0F7FF")
        p   = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(4)
        hdr = p.add_run(title)
        hdr.bold = True
        hdr.font.size  = Pt(10)
        hdr.font.name  = "Calibri"
        hdr.font.color.rgb = RGBColor(*_rgb(accent))
        for item in items:
            ip  = cell.add_paragraph(f"  \u2022  {item}")
            ip.paragraph_format.space_before = Pt(1)
            ip.paragraph_format.space_after  = Pt(1)
            ip.runs[0].font.size = Pt(9.5)
            ip.runs[0].font.name = "Calibri"
 
    if left_items:
        _populate(tbl.rows[0].cells[0], left_title, left_items)
    else:
        _shade_cell(tbl.rows[0].cells[0], "F9FAFB")
 
    if right_items:
        _populate(tbl.rows[0].cells[1], right_title, right_items)
    else:
        _shade_cell(tbl.rows[0].cells[1], "F9FAFB")
 
    doc.add_paragraph()
 
 
# ── Core generator function ────────────────────────────────────────────────────
 
def _generate_resume_docx(self):
    """
    Build and save a polished Word resume from every non-empty DataFrame.
    Skips any section whose DataFrame is empty — no blank headings.
    """
    doc = Document()
 
    # ── Page setup ────────────────────────────────────────────────────────────
    for sec in doc.sections:
        sec.top_margin    = Inches(0.70)
        sec.bottom_margin = Inches(0.70)
        sec.left_margin   = Inches(0.85)
        sec.right_margin  = Inches(0.85)
 
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)
 
    ACCENT = "1E3A8A"   # deep navy — headings, name, accent lines
    GREY   = "4B5563"   # muted grey — secondary contact text
 
    # ═════════════════════════════════════════════════════════════════════════
    #  HEADER: Name + Contact + Links
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.personal_df.empty:
        p = self.personal_df.iloc[0]
 
        # — Full name —
        name_para = doc.add_paragraph()
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        name_para.paragraph_format.space_after = Pt(2)
        nr = name_para.add_run(str(p["Name"]))
        nr.bold            = True
        nr.font.size       = Pt(24)
        nr.font.name       = "Calibri"
        nr.font.color.rgb  = RGBColor(*_rgb(ACCENT))
 
        # — Contact details on one centred line —
        dob   = f"DOB: {p['Date']}/{p['Month']}/{p['Year']}"
        parts = [str(p["Email"]), str(p["Phone Number"]),
                 str(p["Address"]), dob]
        parts = [x for x in parts if x.strip()]
 
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_after = Pt(2)
        cr = cp.add_run("   \u2022   ".join(parts))
        cr.font.size      = Pt(9)
        cr.font.name      = "Calibri"
        cr.font.color.rgb = RGBColor(*_rgb(GREY))
 
    # — LinkedIn / GitHub —
    if not self.links_df.empty:
        ln    = self.links_df.iloc[0]
        links = []
        if str(ln.get("LinkedIn", "")).strip():
            links.append(f"LinkedIn: {ln['LinkedIn']}")
        if str(ln.get("GitHub", "")).strip():
            links.append(f"GitHub: {ln['GitHub']}")
        if links:
            lp = doc.add_paragraph()
            lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            lp.paragraph_format.space_after = Pt(2)
            lr = lp.add_run("   \u2022   ".join(links))
            lr.font.size      = Pt(9)
            lr.font.name      = "Calibri"
            lr.font.color.rgb = RGBColor(*_rgb(GREY))
 
    # Heavy rule below header block
    rule = doc.add_paragraph()
    rule.paragraph_format.space_before = Pt(6)
    rule.paragraph_format.space_after  = Pt(2)
    _add_bottom_border(rule, ACCENT, size="16")
 
    # ═════════════════════════════════════════════════════════════════════════
    #  SCHOOL EDUCATION
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.school_df.empty:
        _section_heading(doc, "Education", ACCENT)
        hdrs = ["Class", "School / Board", "Year of Passing", "Percentage / Score"]
        rows = []
        for _, r in self.school_df.iterrows():
            rows.append([
                r["Class"],
                f"{r['School']}   ({r['Board']})",
                r["Year of Passing"],
                r["Percentage"],
            ])
        _build_table(doc, hdrs, rows)
 
    # ═════════════════════════════════════════════════════════════════════════
    #  HIGHER EDUCATION  (BTech / MTech / PhD merged into one table)
    # ═════════════════════════════════════════════════════════════════════════
 
    he_rows = []
    for df in [self.higher_education_df, self.phd_df]:
        if not df.empty:
            for _, r in df.iterrows():
                he_rows.append([
                    r["Degree"],
                    r["Institution Name"],
                    r["Specialization"],
                    r["Year of Passing"],
                    f"{r['GPA']} / {r['GPA is out of']}",
                ])
 
    if he_rows:
        _section_heading(doc, "Higher Education", ACCENT)
        _build_table(doc,
                     ["Degree", "Institution", "Specialization", "Year", "GPA"],
                     he_rows)
 
    # ═════════════════════════════════════════════════════════════════════════
    #  SKILLS & TOOLS  (side-by-side two-column layout)
    # ═════════════════════════════════════════════════════════════════════════
 
    has_skills = not self.skills_df.empty
    has_tools  = not self.tools_df.empty
 
    if has_skills or has_tools:
        _section_heading(doc, "Skills & Tools", ACCENT)
        _two_col_list(
            doc,
            left_title  = "Technical Skills",
            left_items  = list(self.skills_df["Skill"]) if has_skills else [],
            right_title = "Tools & Technologies",
            right_items = list(self.tools_df["Tool Known"]) if has_tools else [],
            accent      = ACCENT,
        )
 
    # ═════════════════════════════════════════════════════════════════════════
    #  INTERNSHIPS
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.internships_df.empty:
        _section_heading(doc, "Internships", ACCENT)
        for _, r in self.internships_df.iterrows():
            period = (f"{r.get('Start Month','')} {r.get('Start Year','')} "
                      f"– {r.get('End Month','')} {r.get('End Year','')}")
 
            # Role  at  Organisation
            rp = doc.add_paragraph()
            rp.paragraph_format.space_before = Pt(5)
            bold_r = rp.add_run(str(r["Role"]))
            bold_r.bold       = True
            bold_r.font.size  = Pt(10.5)
            bold_r.font.name  = "Calibri"
            at_r = rp.add_run(f"   at   {r['Organization']}")
            at_r.font.size = Pt(10.5)
            at_r.font.name = "Calibri"
 
            # Date range (muted, indented)
            pp = doc.add_paragraph(period)
            pp.paragraph_format.left_indent  = Inches(0.18)
            pp.paragraph_format.space_after  = Pt(4)
            pp.runs[0].font.size      = Pt(9)
            pp.runs[0].font.name      = "Calibri"
            pp.runs[0].font.color.rgb = RGBColor(*_rgb(GREY))
 
    # ═════════════════════════════════════════════════════════════════════════
    #  POSITIONS OF RESPONSIBILITY
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.positions_df.empty:
        _section_heading(doc, "Positions of Responsibility", ACCENT)
        for _, r in self.positions_df.iterrows():
            pp = doc.add_paragraph()
            pp.paragraph_format.space_before = Pt(5)
            br = pp.add_run(str(r["Position"]))
            br.bold = True; br.font.size = Pt(10.5); br.font.name = "Calibri"
            sr = pp.add_run(f"   —   {r['Organization']}")
            sr.font.size = Pt(10.5); sr.font.name = "Calibri"
 
            resp = doc.add_paragraph(f"  \u2022  {r['Responsibility']}")
            resp.paragraph_format.left_indent = Inches(0.18)
            resp.paragraph_format.space_after = Pt(4)
            resp.runs[0].font.size = Pt(10)
            resp.runs[0].font.name = "Calibri"
 
    # ═════════════════════════════════════════════════════════════════════════
    #  PROJECTS
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.projects_df.empty:
        _section_heading(doc, "Projects", ACCENT)
        for _, r in self.projects_df.iterrows():
            # Project name (bold, accent colour)
            pnp = doc.add_paragraph()
            pnp.paragraph_format.space_before = Pt(5)
            pnr = pnp.add_run(str(r["Project Name"]))
            pnr.bold            = True
            pnr.font.size       = Pt(10.5)
            pnr.font.name       = "Calibri"
            pnr.font.color.rgb  = RGBColor(*_rgb(ACCENT))
 
            # Description
            detail = str(r.get("Project Details", "")).strip()
            if detail:
                dp = doc.add_paragraph(detail)
                dp.paragraph_format.left_indent = Inches(0.18)
                dp.runs[0].font.size = Pt(10)
                dp.runs[0].font.name = "Calibri"
 
            # Link
            link = str(r.get("Respective Links", "")).strip()
            if link:
                lp  = doc.add_paragraph(f"Link:  {link}")
                lp.paragraph_format.left_indent = Inches(0.18)
                lp.paragraph_format.space_after = Pt(5)
                lp.runs[0].font.size      = Pt(9)
                lp.runs[0].font.name      = "Calibri"
                lp.runs[0].font.color.rgb = RGBColor(0x2E, 0x86, 0xC1)
 
    # ═════════════════════════════════════════════════════════════════════════
    #  AWARDS & ACHIEVEMENTS
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.awards_df.empty:
        _section_heading(doc, "Awards & Achievements", ACCENT)
        for _, r in self.awards_df.iterrows():
            ap = doc.add_paragraph(f"  \u2022  {r['Award / Achievement']}")
            ap.paragraph_format.left_indent = Inches(0.1)
            ap.paragraph_format.space_after = Pt(2)
            ap.runs[0].font.size = Pt(10)
            ap.runs[0].font.name = "Calibri"
 
    # ═════════════════════════════════════════════════════════════════════════
    #  INTERESTS & HOBBIES
    # ═════════════════════════════════════════════════════════════════════════
 
    if not self.hobbies_df.empty:
        _section_heading(doc, "Interests & Hobbies", ACCENT)
        items = list(self.hobbies_df["Interest / Hobby"])
        hp    = doc.add_paragraph("   |   ".join(items))
        hp.runs[0].font.size = Pt(10)
        hp.runs[0].font.name = "Calibri"
 
    # ═════════════════════════════════════════════════════════════════════════
    #  SAVE TO DOWNLOADS
    # ═════════════════════════════════════════════════════════════════════════
 
    name_slug = "Resume"
    if not self.personal_df.empty:
        name_slug = (self.personal_df.iloc[0]["Name"].strip()
                                                     .replace(" ", "_") + "_Resume")
 
    downloads = os.path.join(os.path.expanduser("~"), "Downloads")
    os.makedirs(downloads, exist_ok=True)
    out_path  = os.path.join(downloads, f"{name_slug}.docx")
 
    doc.save(out_path)
    messagebox.showinfo(
        "Resume Saved ✓",
        f"Your resume has been saved to:\n\n{out_path}"
    )
 
 
# ── Monkey-patch: silently replace finish() in the existing class ──────────────
#    No change to the original class definition is needed.
ResumeGeneratorApp.finish = _generate_resume_docx


root = tk.Tk()
app = ResumeGeneratorApp(root)
root.mainloop()
