# CV project

This project holds Martin Fischer's CVs. Tasks read these files and produce new outputs, mostly CVs tailored to a specific role. The folders are:

- `CVs/`: the master CV and earlier Word CVs written for specific roles. These are the **sources of facts and wording**.
- `templates/`: **Trask layout templates** that define how a new CV looks: a one-slide PowerPoint CV (`.pptx`) and an A4 Word CV (`.docx`).
- `output/`: generated CVs.

In this file, "role CV" means a Word CV in `CVs/` and "layout template" means a file in `templates/`.

## Source CVs (`CVs/`)

- `master_eng.docx` is the **master CV**. It holds all information from every earlier CV version, with duplicates removed. Treat it as the source of truth for facts.
- The other files are **role CVs**, earlier CVs written for specific roles. The role is in the file name ("programator" means programmer, "logistika" means logistics):

| File | Role / focus |
|---|---|
| `project manager 2026_eng.docx` | Senior project manager (newest) |
| `PM 2026_eng.docx` | Senior project manager |
| `PM 2026_trask_eng.docx` | Senior project manager, Trask-internal version with Trask email and office address |
| `project manager 2025_eng.docx` | Senior project manager (PMP, data center migration) |
| `programator 2025 JAVA_eng.docx` | Java developer |
| `programator 2025 fullstack_eng.docx` | Full-stack developer |
| `cyber security 2024_eng.docx` | Project manager with a cybersecurity focus |
| `Datascience 2021_eng.docx` | Team lead / data science |
| `logistika 2021_eng.docx` | Team lead for logistics |
| `project manager 2026 coverLetter_eng.docx` | Cover letter (JetBrains), not a CV |

## Layout templates (`templates/`)

### PowerPoint CV: `EN_mfischer.pptx`, `CZ_mfischer.pptx`

- Some CVs are requested in `.pptx` format. The file name prefix gives the language: `EN_…` is English and `CZ_…` is Czech.
- Each is **one 16:9 slide on the Trask template**, already filled in with Martin's current CV. It has a profile summary, project experience as "Company | Client project" with role, responsibilities and technologies, skills and languages, and certifications.
- Their project-level facts are now in `master_eng.docx` as separate roles under each company: the client projects (Dr. Max BDC integration team at Trask, Energetický a průmyslový holding via CGI, ČEZ Distribuce via KPMG), the roles (Delivery manager, Migration lead, Cyber security architect) and their technologies (Boomi, Cassandra, VMware). The Trask role for Dr. Max, Integration lead (IT analyst), was given by the user and is only in the master. Only Xray for JIRA, listed under the slides' skills, is not in the master. Use the slides for slide wording and layout. If a slide and the master disagree on a fact, the master wins.
- To create a new PPTX CV, copy the file in the right language and edit its text, keeping the Trask layout. Don't rebuild the slide from scratch. Keep it to one slide unless the user asks otherwise.

### A4 Word CV: `Trask_CV_template_A4.docx` (EN), `Trask_CV_template_A4_CZ.docx` (CZ)

- A blank **Trask-branded A4 CV** with `[placeholders]` in square brackets. Use it when a CV is requested in the Trask Word format, and pick the file in the requested language. Both files have the same layout. Everything below applies to both.
- The Czech file is a translation of the English one, e.g. "Pracovní zkušenosti", "Technologie", "Předchozí zaměstnání". Its proofing language is set to Czech, and dates use `MM/RRRR`. Write a Czech CV in Czech. Keep technology and product names, and established English role titles such as "Project Manager", as in the master. For language levels, use the CEFR levels from the master (C1, B2), and "rodilý mluvčí" for Czech.
- If you change the layout of one A4 template, make the same change in the other.
- **Layout ("banner"). There is no page header, and everything is in the body:**
  - **Banner, page 1 only:** a text box named "Banner", across the full page width at the top, with a **dark navy background (`002233`)**. It holds the name and the position in **white**, and the white Trask logo on the right, vertically centred. There is no grade / band field and no photo.
  - **Ribbon on every page:** a light blue text box on the left with the basic information, "At a glance" / "Přehled": years in IT, industries, availability, key skills, certifications, languages with levels, and education.
    - On page 1 it is named "Ribbon p1" and starts under the banner.
    - Every further page has its own full-height copy, named "Ribbon p2", "Ribbon p3" and so on.
    - Text boxes don't flow, so the ribbon text must fit on one page.
  - **Anchoring:** the banner and "Ribbon p1" are anchored in the first body paragraph, an empty spacer with an exact height that pushes the body text below the banner. Every "Ribbon pN" is anchored in the first paragraph of its page. That paragraph has "page break before", so the copy can't move to another page.
  - **Body**, to the right of the ribbon (left page margin 4200 twips, text width 6986 twips): normal paragraphs with the professional summary (3–4 sentences, max 60 words), "Work experience" / "Pracovní zkušenosti", and "Previous employment" / "Předchozí zaměstnání" (one line per job: company | position, then the years on a right tab).
  - Footer "© 2026 Trask Solutions. All rights reserved. / Confidential".
  - There is no location field. A CV never contains a locality (see the rules below).
  - **Editing text boxes:** to edit the ribbon or banner in Python, edit the paragraphs in their `w:txbxContent`. `document.paragraphs` does not see them. Edit "Ribbon p1" only; `tools/cv_pages.py` copies it to the other pages. When Word saves the file, it adds a second copy of each text box for older Word versions (`mc:Fallback`). Ignore that copy.
- **After every content change of an A4 CV, run `python -I tools/cv_pages.py "<in.docx>" "<out.docx>"`.**
  - It removes the old page breaks and ribbon copies, simulates the layout, and forces a page break wherever a page is full. It prefers to break before an employer headline or project title near the end of the page.
  - It then anchors a ribbon copy on every page after the first. Running it again on its own output gives the same result.
  - Then check the result with `tools/layout_sim.py`.
- **Experience grouped by employer:**
  - Each employer gets a headline with its full name and its date range on a right tab. The headline is bold blue, 10.5 pt, on a light blue band (`F2F6FF`).
  - The employer's projects follow, newest first. Each has a title, a line "Client: …" or "Sector: …" ("Klient:" / "Sektor:" in Czech), "Role:", an optional 1–2 sentences on what the project delivered, bullets and "Technologies:".
  - **Dates appear only in the employer headlines**, never in project blocks. Order the employers newest first.
  - The template has two employers with three project blocks. Copy or remove employer headlines and project blocks as needed.
- In the banner, write the name **without academic titles** ("Martin Fischer", not "Ing. Martin Fischer, Ph.D."). The degrees belong only in the education section.
- An A4 CV from this template fits on **one page** by default. Keep the summary within 60 words, use about three project blocks with 2–3 short bullets each, and keep "Previous employment" to one line per job. If the content doesn't fit, cut older or less relevant items rather than shrinking fonts or margins.
- If the user asks for **two pages**, the body text continues on page 2, which has no banner but its own ribbon copy (set by `tools/cv_pages.py`). Then:
  - Use more project blocks, up to about seven, with 2–4 bullets each.
  - Move education from the ribbon to an "Education" / "Vzdělání" section at the end of the body, in the "Previous employment" line format.
  - An example is `output/Trask - IT analytik - Martin Fischer.docx`.
- To create a CV, copy the template and replace the placeholders, keeping its styles and layout.
  - Build new paragraphs by copying existing ones of the same kind. In a file that Word has saved, some runs have no explicit size or colour, because Word moved them to the document defaults. So set the font size and colour explicitly where a style matters, e.g. on the employer headline.
  - Remove `w14:paraId` / `w14:textId` from copied paragraphs, so the paragraph IDs stay unique.
- Do not add a grade / band or a photo. They were deliberately removed from the template.
- The older table layout (sidebar and main column as two table cells) is in `backup/Trask_CV_template_A4*_before-ribbon_2026-11-28.docx`. Don't use it for new CVs. Don't put the ribbon in the page header either; the user rejected that.
- Fill each placeholder only with facts from the master. Some fields usually have no source in the files: availability, team size, and measurable results. For these, ask the user or remove the field. Never leave a `[placeholder]` in the output.
- The template describes clients by industry, e.g. "Large Czech bank". Ask the user whether to name the client or describe it by industry.

## Rules for creating a CV

- Use only information from these files. Never invent experience, dates, numbers, certifications or contacts.
- Take facts from `master_eng.docx`. Use a matching role CV for role-specific wording, emphasis and structure. If a role CV and the master disagree on a date, title or level, the master wins. Conflicts were resolved there by taking the value from the newest CV.
- Include only experience that is **related to the target role and recent**. Shorten older or unrelated jobs to one line, or leave them out.
- A Word CV must be **no longer than 2 pages** (A4). A CV on the Trask A4 template is **one page**, or two pages if the user asks for it. A PPTX CV is one slide.
- If you are not sure which experience to use, **ask the user**: list the candidate items and propose a choice.
- `dNation` (Java developer, Apr 2022–Sep 2025) appears only in the `programator 2025` role CVs. It overlaps the full-time CGI job, so it was deliberately left out of the master. Do not use it without asking.
- **Never write any locality** in a CV:
  - no "Location" / "Lokalita" field
  - no home address, city or country of residence
  - no addresses or cities of employers or offices

  Company names that contain a country, such as "KPMG Česká republika", are fine.
- Use the personal contact details from the master, but only email and phone, never the address. Use the Trask contact details only for Trask-internal CVs, again without the office address.

## Translating a CV

- If the user asks to translate a CV (e.g. a Czech CV in `output/` into English), translate it **as is**: do not omit, shorten, merge or add anything, and keep the same projects, bullets, sentences and order.
- Fix only typos and incorrectly written names (e.g. "Lucichart" → "Lucidchart"), and tell the user what you fixed.
- Do not shorten the text to fit the page. If the translation gets longer and the layout gets tight, keep the full text, run `tools/cv_pages.py` and `tools/layout_sim.py`, and tell the user the result.

## Output

- Save new documents as new `.docx` or `.pptx` files in `output/` (create it if it is missing). Never overwrite `master_eng.docx`, the role CVs, or the files in `templates/`.
- `python-docx` and `python-pptx` are installed. `pandoc` and LibreOffice are not, so pages and slides can't be rendered here. Keep the length conservative, and ask the user to check the page count in Word and that the text fits on the slide in PowerPoint.
- **Check the page count of every A4 CV** with `python -I tools/layout_sim.py "<cv.docx>" [-v]` before handing it over. It simulates the Word layout with the real Arial metrics and prints `ESTIMATED PAGES` and the free space on the last page.
  - It is an estimate, so aim for at least about 1 cm free.
  - Use `-v` to list every paragraph with its line count. It shows lines that wrap where they shouldn't, such as a "Previous employment" date line counted as 2 lines. Shorten those lines.
  - It works only for the Trask A4 template layout (the banner layout and the older table layout).
  - For the banner layout, it also checks that every ribbon's text fits its text box. It warns when the number of pages and the number of ribbon copies differ, which means `tools/cv_pages.py` needs to run.
  - It can read a CV even while it is open in Word.
- The files are in OneDrive. If Python gets "Permission denied" or "Package not found" for a file, the file is probably open in Word or PowerPoint. Copy it to the scratchpad with `cat src > dst` in Bash and read the copy. Writing to a file that is open in Word fails with "Device or resource busy". Ask the user to close it.
