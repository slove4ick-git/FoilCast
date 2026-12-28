# Novice test (to be run by a person, not by the developer or an AI)

**Goal.** Verify the acceptance criterion of phase 4: a person who has never used the program downloads a template (or uses the
in-program tables), fills it in **without Excel** and gets a report in **at most 3 actions**, without help.

This protocol is a checklist for the observer. The automatic tests (`tests/phase4_test.py::NoviceFlowTests`,
`tests/gui_phase4_test.py`) only prove that the mechanism works; they do **not** replace this test.

## Preparation

* Windows 10/11 PC; a portable build of the program (`dist\FoilCast`), `data` and `input` folders empty.
* Excel may be installed, but the tester must not need it. Ideally test also on a PC where only LibreOffice or WPS is installed.
* Prepare a small **synthetic** data set (a text file or paper) with 3 items, 3 consumption rows per item, stock balances and a stock
  date. Do not use real company data.
* The tester gets only `docs/USER_GUIDE.md` (print the first page) — no verbal help.

## Procedure (observer writes down time and every hesitation)

| # | Task given to the tester | Expected actions |
|---|---|---|
| 1 | "Create a report from this data (paper/text file)." Path A: type or paste into the program. | Data ▸ Enter data manually → fill 3 tables → Save and create report |
| 2 | Same task with a template. Path B. | Data ▸ Download template → fill in a text editor/any program → drag the file in → Create report |
| 3 | "The accounting system exports this file (give a CSV with other column names). Use it." | Data ▸ Import wizard → accept the suggestions → save profile → choose it → Create report |
| 4 | "You have no orders. Make a report without them." | Tick *Only stock and consumption* → Create report |
| 5 | "Open the report." | Open report; if no spreadsheet program is installed, note what happens |

## Observation sheet (fill in per task)

| Task | Start | End | Actions counted (clicks on program buttons/drops) | Asked for help? | Where did they hesitate? | Error messages seen | Did they understand them? | Result opened and correct? |
|---|---|---|---|---|---|---|---|---|

## Pass criteria

* tasks 1 and 2: **≤ 3 actions** from opening the program to a finished report, no help, no Excel needed;
* every error message was understood and the tester fixed the cause without help;
* the tester can say what the yellow/red cells mean and what to do with the example rows;
* nothing in the program or in the input files was damaged (check the `input` folder and the `.bak` files).

## After the test

Record every hesitation and wrong turn as an issue (title: *Novice test: …*) with the screen and the task number, fix the text or the
flow, and repeat with another person. Do not "explain" the program during the test — a hesitation is the result.
