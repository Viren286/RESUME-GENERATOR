# Resume Generator

A small Tkinter desktop app that walks you through your details step by step and produces a formatted Word (`.docx`) resume.

## Run it

```bash
pip install -r requirements.txt
python RESUME_GENERATOR.PY
```

Tkinter ships with most Python installers. On Linux you may need `sudo apt install python3-tk`.

## What it asks for

1. Personal details: name, email, phone, date of birth, address (all required)
2. School education: Class 10th (required) and Class 12th (optional)
3. Higher education: BTech (required), MTech and PhD (optional)
4. Skills and tools
5. Internships, positions of responsibility, awards, hobbies
6. Projects
7. LinkedIn and GitHub links

Each step checks its input before moving on: email and phone format, a real date of birth, 4-digit years, percentages from 0 to 100, and a GPA no higher than its scale.

## Output

Clicking **Generate Resume** saves `<Your_Name>_Resume.docx` to your `Downloads` folder. Sections you left empty are left out of the document.

## Tests

The validators and the `.docx` output are tested without opening any windows:

```bash
pip install pytest
python -m pytest
```
