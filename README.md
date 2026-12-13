# EcoOils Project – JMS & JHA Builder

Single-file web app (`index.html`, v1.2.1) for Work Method Statements (JMS) and Job Hazard Analyses (JHA, form QF/HS/01-02), with automatic revisions and lessons learned attached.

## What it does
- **Review a contractor JHA**: import Excel / Word / CSV or paste rows. The **Council check** flags missing hazards, missing or weak controls (PPE-only, vague, wordy), low RAM on high-risk work, missing Life Saving Rules. One click fixes or adds the library's crisp controls.
- **Build from library**: type the task steps, the app fills hazards and controls from the hazard library. No AI at run time, no cost.
- **Hazard library** (646 hazards, 19 activities, no contractor or site names). Every issued JHA refills it: matches raise a count, new hazards and controls go to a Pending list for approval.
- **Print in English, Malay, Bahasa Indonesia, or two at once** (first language black, second blue). Library and typed text are translated through your own Apps Script (Google's built-in translate, free) and can be edited before printing.
- Revisions, lessons learned, "check a printed copy" as before.

## Files
- `index.html` – the app (works offline on its own).
- `Code.gs` (v1.1.0) – Apps Script backend (Sheets index + Drive files). Run `setup()` once, then deploy as a Web app (Execute as: Me, Access: Anyone). New in 1.1.0: `libGet`/`libSave` (shared library overlay) and `translate`.
- PINs are set only through the email reset flow.
