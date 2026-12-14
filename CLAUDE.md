# CV project

This project holds Martin Fischer's CVs. Tasks read these files and produce new outputs, mostly CVs tailored to a specific role. The folders are:

- `CVs/`: the master CV and earlier Word CVs written for specific roles. These are the **sources of facts and wording**.
- `templates/`: **layout templates** that define how every new CV looks: a one-slide PowerPoint CV (`.pptx`) and an A4 Word CV (`.docx`). They carry the Trask logo and colours. A CV for another company keeps the layout and changes only the logo and colours (see "CVs for another company"). The templates define **only the design, not the length**: every Word CV has two pages (see "Rules for creating a CV").
- `companies/`: generated CVs and other results, one folder per job application (see "Output").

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

### A4 Word CV: `CV_template_A4.docx` (EN), `CV_template_A4_CZ.docx` (CZ)

- A blank **Trask-branded A4 CV** with `[placeholders]` in square brackets. Use it when a CV is requested in the Trask Word format, and pick the file in the requested language. Both files have the same layout. Everything below applies to both.
- The Czech file is a translation of the English one, e.g. "Pracovní zkušenosti", "Technologie", "Předchozí zaměstnání". Its proofing language is set to Czech, and dates use `MM/RRRR`. Write a Czech CV in Czech. Keep technology and product names, and established English role titles such as "Project Manager", as in the master. For language levels, use the CEFR levels from the master (C1, B2), and "rodilý mluvčí" for Czech.
- If you change the layout of one A4 template, make the same change in the other.
- **Layout ("banner"). There is no page header, and everything is in the body:**
  - **Banner, page 1 only:** a text box named "Banner", across the full page width at the top, with a **dark navy background (`002233`)**. It holds the name and the position in **white**, and the white Trask logo on the right, vertically centred. There is no grade / band field and no photo.
  - **Ribbon on every page:** a light blue text box on the left with the basic information, "At a glance" / "Přehled": years in IT, industries, availability, key skills, technical skills, certifications and languages with levels. Education is in the body (see below).
    - **Every CV has both "Key skills" / "Klíčové dovednosti" and "Technical skills" / "Technické dovednosti"** (the user's rule). Take the technical skills from the master's "Technical Skills", choose them for the posting, and keep each bullet to one short line.
    - On page 1 it is named "Ribbon p1" and starts under the banner.
    - Every further page has its own full-height copy, named "Ribbon p2", "Ribbon p3" and so on.
    - Text boxes don't flow, so the ribbon text must fit on one page.
  - **Anchoring:** the banner and "Ribbon p1" are anchored in the first body paragraph, an empty spacer with an exact height that pushes the body text below the banner. Every "Ribbon pN" is anchored in the first paragraph of its page. That paragraph has "page break before", so the copy can't move to another page.
  - **Body**, to the right of the ribbon (left page margin 4200 twips, text width 6986 twips): normal paragraphs with the professional summary (3–4 sentences, max 60 words), "Work experience" / "Pracovní zkušenosti", and "Previous employment" / "Předchozí zaměstnání" (one line per job: company | position, then the years on a right tab).
  - The template's footer holds "© 2026 Trask Solutions. All rights reserved. / Confidential". **Remove this footer text in every CV** (see the rules below). The footer stays empty.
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
- An A4 CV **always has two pages**, although the blank template fills only one: the template defines only the design, not the length (the user's rule). The body text continues on page 2, which has no banner but its own ribbon copy (set by `tools/cv_pages.py`).
  - Keep the summary within 60 words. Use up to about seven project blocks with 2–4 bullets each, and keep "Previous employment" to one line per job.
  - Put education in an "Education" / "Vzdělání" section at the end of the body, in the "Previous employment" line format, not in the ribbon.
  - If the content doesn't fit on two pages, cut older or less relevant items rather than shrinking fonts or margins. If page 2 stays mostly empty, add relevant items from the master.
  - An example is `companies/2026_it-delivery-manager_kosik/Košík - IT Delivery Manager - Martin Fischer.docx`.
- To create a CV, copy the template and replace the placeholders, keeping its styles and layout.
  - Build new paragraphs by copying existing ones of the same kind. In a file that Word has saved, some runs have no explicit size or colour, because Word moved them to the document defaults. So set the font size and colour explicitly where a style matters, e.g. on the employer headline.
  - Remove `w14:paraId` / `w14:textId` from copied paragraphs, so the paragraph IDs stay unique.
- Do not add a grade / band or a photo. They were deliberately removed from the template.
- The older table layout (sidebar and main column as two table cells) is in `backup/Trask_CV_template_A4*_before-ribbon_2026-11-28.docx`. Don't use it for new CVs. Don't put the ribbon in the page header either; the user rejected that.
- Fill each placeholder only with facts from the master. Some fields usually have no source in the files: availability, team size, and measurable results. For these, ask the user or remove the field. Never leave a `[placeholder]` in the output.
- The template describes clients by industry, e.g. "Large Czech bank". Ask the user whether to name the client or describe it by industry.

### CVs for another company: change only the logo and colours

- **Every CV uses the format of a layout template** in `templates/`: the A4 Word CV or the PPTX slide. Don't design a new layout or use another font, even when the CV is for another company.
- For a CV aimed at another company (e.g. a job application), keep the template's layout, structure, font and the rules above, and change only:
  - **Logo:** replace the Trask logo in the banner with the company's official logo, in its white version for the dark banner. Keep its position and adjust only the size to the logo's aspect ratio.
  - **Colours:** take the company's brand palette, ideally from its official brand guide or brand assets page, and map the template's colour roles:

    | Template colour | Used for | Replace with |
    |---|---|---|
    | `002233` (fill) | banner background | the brand's dark colour, ideally the background its guide uses for the white logo |
    | `002233` (text) | body text | the brand's dark text colour |
    | `0055FF` | section headings, employer names, "Role:" labels, bullets | the brand's primary colour |
    | `F2F6FF` | ribbon, employer bands | the brand's light background colour |
    | `667A85` | secondary text, dates, footer | the brand's grey |
    | `D7DDE1` | line under section headings | a light tint of the primary colour |

  - Recolour "Ribbon p1" before running `tools/cv_pages.py`; the ribbon copies take its colour.
- Trask-only text must not stay in such a CV: the footer text is removed (as in every CV), and the document title and author become Martin Fischer.
- Examples are `companies/2026-senior project lead-datamole/Datamole - Senior Project Lead - Martin Fischer.docx` (Datamole: banner `2B422D`, primary green `1B892D`, light background `F0FDF1`, grey `7F7F7F`, text `333333`, heading line `D1E7D5`) and the Košík.cz CV in `companies/2026_it-delivery-manager_kosik/` (only the logo purple `651B69` is Košík's own; the tints and greys are derived from it).

## Rules for creating a CV

- Use only information from these files. Never invent experience, dates, numbers, certifications or contacts.
- Take facts from `master_eng.docx`. Use a matching role CV for role-specific wording, emphasis and structure. If a role CV and the master disagree on a date, title or level, the master wins. Conflicts were resolved there by taking the value from the newest CV.
- Include only experience that is **related to the target role and recent**. Shorten older or unrelated jobs to one line, or leave them out.
- A Word CV always has **exactly 2 pages** (A4), every time; the templates define only the design, not the length. A PPTX CV is one slide.
- If you are not sure which experience to use, **ask the user**: list the candidate items and propose a choice.
- `dNation` (Java developer, Apr 2022–Sep 2025) appears only in the `programator 2025` role CVs. It overlaps the full-time CGI job, so it was deliberately left out of the master. Do not use it without asking.
- **No copyright or confidentiality notice in a CV:** never write "Confidential" / "Důvěrné" or "© 2026 … All rights reserved." / "© 2026 … Všechna práva vyhrazena." anywhere in a CV, including the footer.
- **Write the CV in the first person**, never in the third person. The professional summary starts e.g. "Jsem certifikovaný senior delivery manažer …" / "I am a certified senior delivery manager …", and continues with "Řídil jsem …", "Využívám …" (not "Řídil …", "Využívá …"). Bullets in project blocks may stay as short noun phrases ("Koordinace testování …"), which have no grammatical person.
- **End the professional summary with this sentence**, verbatim: "V neposlední řadě se vyznám i v posledních trendech vývoje s využitím AI." (English: "Last but not least, I am well versed in the latest trends in AI-assisted development."). It replaces a closing sentence such as "Při řízení využívám AI (Claude)."; Claude can still appear in the skills and project bullets. The sentence counts towards the 60-word limit.
- **Highlight the client-facing lines** at employers that provide IT services to other companies (Trask, CGI): the master's "Client facing manager responsible for client satisfaction …" (Trask, senior project manager) and "Key client-facing accountant …" (CGI, delivery manager). Put each as the first bullet of its project, with the lead phrase in bold (e.g. "**Client-facing manažer:** spokojenost klienta a sběr zpětné vazby pro zlepšení").
- **Never use the MALÍČKOV s.r.o. experience** (freelance project lead and software architect, Feb 2018 – Mar 2019) in a CV, not even as a line in "Previous employment". It stays in the master only as a record.
- **Education:** always show the Bc., Ing. and Ph.D. degrees together as one entry, e.g. "University of West Bohemia | Bc., Ing., Ph.D., mathematics | 2006 – 2016". Never mention the red diploma (first-class degree).
- **Always include the Manchester, Berlin and South Ural internships** (Manchester Metropolitan University, Technical University of Berlin, South Ural State University) in every CV. The master has the South Ural one as a study internship, Sep – Dec 2011: write it as "South Ural State University | study internship | 2011" (Czech: "Jihouralská státní univerzita | studijní stáž | 2011"), without the city.
- **Never write any locality** in a CV:
  - no "Location" / "Lokalita" field
  - no home address, city or country of residence
  - no addresses or cities of employers or offices

  Company names that contain a country, such as "KPMG Česká republika", are fine.
- Use the personal contact details from the master, but only email and phone, never the address. Use the Trask contact details only for Trask-internal CVs, again without the office address.

## Translating a CV

- If the user asks to translate a CV (e.g. a Czech CV in `companies/` into English), translate it **as is**: do not omit, shorten, merge or add anything, and keep the same projects, bullets, sentences and order.
- Fix only typos and incorrectly written names (e.g. "Lucichart" → "Lucidchart"), and tell the user what you fixed.
- Do not shorten the text to fit the page. If the translation gets longer and the layout gets tight, keep the full text, run `tools/cv_pages.py` and `tools/layout_sim.py`, and tell the user the result.

## Output

- Save all results (CVs, answers to application questions, other documents) in `companies/`, in a **new folder per job application** named `year_company_job-title`:
  - `year` is the year of the application, e.g. `2026`.
  - `company` is the company name, lowercase, without diacritics, spaces replaced by hyphens, e.g. `ntt-data`.
  - `job-title` is the position from the job posting, lowercase, without diacritics, words joined by hyphens, e.g. `support-service-delivery-manager`.
  - Example: `companies/2026_ntt-data_support-service-delivery-manager/`. Name the CV file inside as `<Company> - <Position> - Martin Fischer.docx`.
  - If the folder for the application already exists, save into it. Folders created before this rule may use older name formats; leave them as they are unless the user asks to rename them.
- Save the URL of the original job advertisement in **`URL.txt`** in every application folder. Write it as plain text (UTF-8), with only the URL as the user gave it, e.g. the jobs.cz page of the posting. If the user gave only the posting text or the company's home page, ask them for the URL of the advertisement. If the advertisement has no URL, there is no `URL.txt`; the user saves the advertisement as a PDF in the folder instead (e.g. AGEL, Česká spořitelna).
- Save **cover letters as Word `.docx`** in the application folder, named `<Company> - <Position> - Martin Fischer - cover letter.docx` (Czech: `… - motivační dopis.docx`). Use the same font (Arial) and colours as the CV for that application. Use only facts from the master, never write a locality (no address or city), and use only the email and phone from the master. **Don't create a PDF of a cover letter**; the user exports it manually.
  - Every cover letter starts with the greeting "Vážená paní, vážený pane," on its own line, and the first paragraph starts with "Rád bych se zúčastnil výběrového řízení na pozici <position> ve společnosti <company>." (in an English letter the equivalent: "Dear Sir or Madam, I would like to take part in the selection process for the position of <position> at <company>.").
  - The first paragraph continues, verbatim: "Projektový management mám nejen zažitý z praxe, ale i podložený několika certifikacemi. Díky komunikačním dovednostem a silnému technologickému backgroundu umím komunikovat jak s byznysem, tak s technickými členy týmu." (English equivalent: "I have not only mastered project management in practice but also backed it with several certifications. Thanks to my communication skills and strong technology background, I can communicate with both the business and the technical members of the team.").
  - Write the rest of the body in **general form**: what Martin is used to doing ("Řídím end-to-end dodávky …", "Jsem zvyklý …", "Mám zkušenosti s …"), not a description of the individual positions, so don't name employers or roles. Name a role only when the user asks to highlight it.
  - **Mention the AI software development factory** in every cover letter: Martin took an active part in designing, building and running an AI-enabled software development factory (master: Trask), which can be used to speed up development or make it cheaper. E.g. "Mám také zkušenosti s vybudováním AI vývojové továrny, díky které lze vývoj softwaru zrychlit nebo zlevnit." (English: "I also have experience with building an AI software development factory that can speed up software development or make it cheaper."). It is one of the 3–4 points of the body.
  - End the letter with the **list of certifications** from the master. In a letter for a project manager position, give it as the last paragraph before the closing ("S pozdravem"), in this sense: "Díky mnohaleté praxi i absolvovaným certifikacím (PMP, PRINCE2, CSM, CompTIA Security+) mám skvěle zvládnuté vedení projektů od A do Z a mohu být pro vaši firmu cenným přínosem." (English: "Thanks to many years of practice and the certifications I hold (PMP, PRINCE2, CSM, CompTIA Security+), I have mastered managing projects from A to Z and can be a valuable asset to your company."). Don't list the certifications again as bullets.
  - Keep the letter to **at most 1400 characters** including spaces, and use most of that room. Count the body paragraphs only (without the contact header, date, recipient, subject line, greeting, closing and signature). The opening, the verbatim sentences above and the closing paragraph with the certifications count towards it, so the rest has room for only 3–4 short points: the ones the user asked to highlight, then the ones that match the posting best.
  - If the user has edited a cover letter in Word, don't rebuild or overwrite it; make requested changes in their version.
- Save answers to application questions and any other text output as plain text `.txt` files (UTF-8), never as Markdown `.md`. Write them as plain text without Markdown syntax (no `#` headings, `**bold**` or `-` bullet lists).
- Save new documents as new `.docx` or `.pptx` files. Never overwrite `master_eng.docx`, the role CVs, or the files in `templates/`.
- **Create a PDF export of every CV**, in the same folder and with the same name as the `.docx`, but ending `.pdf`. Run `powershell -NoProfile -ExecutionPolicy Bypass -File tools/export_pdf.ps1 "<cv.docx>" ["<cv2.docx>" …]`.
  - It opens the CV read-only in the locally installed Word, exports the PDF and closes the CV without saving. If Word was already running, it stays open with the user's documents untouched.
  - It prints the page count that Word reports. That count is exact, so use it to confirm the `layout_sim.py` estimate.
  - Export again after every change to the `.docx`, so the PDF always matches it. Export only after `tools/cv_pages.py` and `tools/layout_sim.py` have run.
  - To check the layout visually, render the PDF pages to PNG with PyMuPDF (`import pymupdf`) and look at them.
- `python-docx` and `python-pptx` are installed. `pandoc` and LibreOffice are not. Word is installed and is used for the PDF export (see above). Keep the length conservative, and ask the user to check that the text fits on the slide in PowerPoint.
- **Check the page count of every A4 CV** with `python -I tools/layout_sim.py "<cv.docx>" [-v]` before handing it over. It simulates the Word layout with the real Arial metrics and prints `ESTIMATED PAGES` and the free space on the last page.
  - It is an estimate, so aim for at least about 1 cm free.
  - Use `-v` to list every paragraph with its line count. It shows lines that wrap where they shouldn't, such as a "Previous employment" date line counted as 2 lines. Shorten those lines.
  - It works only for the Trask A4 template layout (the banner layout and the older table layout).
  - For the banner layout, it also checks that every ribbon's text fits its text box. It warns when the number of pages and the number of ribbon copies differ, which means `tools/cv_pages.py` needs to run.
  - It can read a CV even while it is open in Word.
- The files are in OneDrive. If Python gets "Permission denied" or "Package not found" for a file, the file is probably open in Word or PowerPoint. Copy it to the scratchpad with `cat src > dst` in Bash and read the copy. Writing to a file that is open in Word fails with "Device or resource busy". Ask the user to close it.
