"""
Tests for RESUME_GENERATOR.PY that run without a display.

tkinter is replaced by a stub so the module can be imported headlessly.
Run with:  python -m pytest
"""
import importlib.util
import os
import sys
import types
from importlib.machinery import SourceFileLoader

import pandas as pd
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


@pytest.fixture(scope="module")
def rg():
    tk = types.ModuleType("tkinter")
    mb = types.ModuleType("tkinter.messagebox")
    mb.showerror = mb.showinfo = lambda *a, **k: None
    tk.messagebox = mb
    saved = {k: sys.modules.get(k) for k in ("tkinter", "tkinter.messagebox")}
    sys.modules["tkinter"], sys.modules["tkinter.messagebox"] = tk, mb
    loader = SourceFileLoader("resume_generator", os.path.join(ROOT, "RESUME_GENERATOR.PY"))
    spec = importlib.util.spec_from_loader("resume_generator", loader)
    module = importlib.util.module_from_spec(spec)
    loader.exec_module(module)
    yield module
    for k, v in saved.items():
        if v is None:
            sys.modules.pop(k, None)
        else:
            sys.modules[k] = v


class Entry:
    def __init__(self, value):
        self.value = value

    def get(self):
        return self.value


@pytest.mark.parametrize("email,ok", [
    ("viren@iiitd.ac.in", True), ("a.b+c@gmail.com", True),
    ("abc@", False), ("no-at-sign.com", False), ("a@b", False),
])
def test_email(rg, email, ok):
    assert rg.is_valid_email(email) is ok


@pytest.mark.parametrize("phone,ok", [
    ("9310483163", True), ("+91 93104 83163", True), ("(011) 2345-6789", True),
    ("12345", False), ("98a7654321", False),
])
def test_phone(rg, phone, ok):
    assert rg.is_valid_phone(phone) is ok


def test_dates(rg):
    assert rg.is_valid_date("29", "02", "2004")      # leap year
    assert not rg.is_valid_date("30", "02", "2004")
    assert not rg.is_valid_date("1", "1", "2999")    # future
    assert not rg.is_valid_date("x", "1", "2000")


def test_safe_filename(rg):
    assert rg.safe_filename("Viren/Poswal: CV") == "VirenPoswal_CV"
    assert rg.safe_filename("///") == "Resume"


def test_degree_validation(rg):
    app = rg.ResumeGeneratorApp.__new__(rg.ResumeGeneratorApp)
    base = {"Degree": "BTech", "Institution Name": Entry("IIITD"), "Specialization": Entry(""),
            "Year of Passing": Entry("2028"), "GPA": Entry("8.5"), "GPA is out of": Entry("10")}
    assert app.validate_degree(base) is None
    assert "can't be more" in app.validate_degree({**base, "GPA": Entry("11")})
    assert "4-digit" in app.validate_degree({**base, "Year of Passing": Entry("28")})
    assert "required" in app.validate_degree({**base, "Institution Name": Entry("")})


def test_generated_resume_includes_links_and_internship(rg, tmp_path, monkeypatch):
    monkeypatch.setenv("HOME", str(tmp_path))
    monkeypatch.setenv("USERPROFILE", str(tmp_path))
    app = rg.ResumeGeneratorApp.__new__(rg.ResumeGeneratorApp)
    app.personal_df = pd.DataFrame([{"Name": "Test User", "Email": "t@x.com", "Phone Number": "9999999999",
                                     "Date": "1", "Month": "1", "Year": "2005", "Address": "Delhi"}])
    app.school_df = pd.DataFrame([{"Class": "10th", "Year of Passing": "2020", "School": "S",
                                   "Board": "CBSE", "Percentage": "95"}])
    app.higher_education_df = pd.DataFrame([{"Degree": "BTech", "Institution Name": "IIITD",
                                             "Specialization": "CSAM", "Year of Passing": "2028",
                                             "GPA": "8.5", "GPA is out of": "10"}])
    app.phd_df = app.tools_df = app.positions_df = app.awards_df = app.projects_df = pd.DataFrame()
    app.skills_df = pd.DataFrame([{"Skill": "Python"}])
    app.hobbies_df = pd.DataFrame([{"Interest / Hobby": "Chess"}])
    app.internships_df = pd.DataFrame([{"Organization": "Org", "Role": "SDE Intern", "Start Month": "",
                                        "Start Year": "", "End Month": "", "End Year": "",
                                        "Description (what you did)": "Built X"}])
    app.linkedin_entry, app.github_entry = Entry("linkedin.com/in/test"), Entry("github.com/test")

    app.finish()

    from docx import Document
    out = tmp_path / "Downloads" / "Test_User_Resume.docx"
    text = "\n".join(p.text for p in Document(out).paragraphs)
    assert "LinkedIn: linkedin.com/in/test" in text
    assert "GitHub: github.com/test" in text
    assert "Built X" in text
