# Contacts Automation — Two Architectures, One Process

**Neta Sherman** · UiPath Studio · self-taught RPA project

Two fully independent implementations of the same end-to-end business process, built in
UiPath Studio. The point of the project is not the process — it is the comparison: the same
result reached through two fundamentally different automation strategies, both generic enough
to run on any number of records.

---

## The process

For every contact row in an Excel file, the automation:

1. Reads the contact's data from the row.
2. Creates a new contact card in Outlook and fills full name, email and phone.
3. Opens a Google search for the contact's full name.
4. Decides the **Job Title** value by comparing the phone in the file to the phone from Google,
   and writes it into the card.
5. Saves and closes the card.
6. Writes the current date and time back to Excel, into the "handled at" column.
7. Moves to the next row, and stops on its own when the rows run out.

### Job Title decision rule

| Condition | Value written |
|---|---|
| Google-phone column is empty | `לא קיים בגוגל` |
| Phone in file equals phone from Google | `הטלפון בגוגל תואם` |
| Phone in file differs from phone from Google | `הטלפון בגוגל אינו תואם` |

---

## The two solutions

| | Solution A — UI Automation | Solution B — Excel Backend |
|---|---|---|
| **File** | `Solution_A_UI_Automation.xaml` | `Solution_B_Excel_Backend.xaml` |
| **Excel state** | open on screen | closed |
| **Reading** | Name Box navigation, `Ctrl+Insert`, `Get From Clipboard` | `Excel Application Scope` + `Read Cell` |
| **Writing the date** | typed into the cell like a user | VBA macro via `Invoke VBA` |
| **Depends on** | GUI, window titles, timing | the file itself, no interface |
| **Upside** | works against any application, including ones with no programmatic interface | fast and stable, no timing assumptions |
| **Cost** | more fragile to screen state and timing | only exists when the data format allows it |

The core — Outlook, Google and the decision logic — is identical in both. Only the Excel layer
changes. That separation is the whole design idea.

---

## Design constraints, set up front

The project was deliberately built with a restricted activity set, to force clean logic instead
of leaning on convenience activities.

**Allowed:** `Use Application/Browser`, `Click`, `Keyboard Shortcuts`, `Type Into`,
`Get From Clipboard`, `If`, `Else If`, `Assign`, `Terminate Workflow`.
For Solution B additionally: `Excel Application Scope`, `Read Cell`, `Invoke VBA`.

**Not used:** `While`, `Do While`, `For Each`, `For Each Row`, `Write Cell`, `Read Range`.

The consequence is the most interesting part of the project: **the loop was built without a loop
activity**, at the `Flowchart` level — a single node pointing back at itself, with a counter
variable at `Flowchart` scope and an exit condition on an empty row. Full explanation in
[`docs/SOLUTION_DESIGN.md`](docs/SOLUTION_DESIGN.md).

---

## Repository layout

```
Neta-Sherman-Contacts-Automation/
├── README.md
├── .gitignore
├── ContactsAutomation/            the UiPath project
│   ├── project.json
│   ├── Solution_A_UI_Automation.xaml
│   ├── Solution_B_Excel_Backend.xaml
│   ├── WriteDate.txt              the VBA macro
│   ├── Contacts.xlsx              sample data
│   └── .screenshots/              captured element images for selectors
└── docs/
    ├── SOLUTION_DESIGN.md         algorithm, loop mechanism, per-solution build
    ├── ROADMAP.md                 status, test plan, possible extensions
    ├── Project_Overview_Neta_Sherman.docx / .pdf
    └── Technical_Design_Neta_Sherman.docx / .pdf
```

---

## Running it

**Requirements:** Windows, UiPath Studio, Microsoft Excel, Microsoft Outlook, Google Chrome
with the UiPath Browser Automation extension enabled.

Open the `ContactsAutomation` folder in Studio via *Open a Local Project* and select
`project.json`. Run with **Debug File (F6)**, and do not touch the mouse or keyboard during
the run.

**Before either run:** column F in `Contacts.xlsx` must be empty. Cell **E2 is intentionally
blank** — it is what triggers the "not found on Google" branch.

**Solution A:** `Contacts.xlsx` open and in edit mode (not Protected View), Outlook on the
People view with no card open, Chrome open.

**Solution B:** `Contacts.xlsx` closed, Outlook on People, Chrome open, and in Excel
*Trust access to the VBA project object model* must be enabled
(File → Options → Trust Center → Trust Center Settings → Macro Settings).

**Switching between the solutions:** close Excel **without saving**, which clears the
timestamps from the previous run.

Both runs must produce the same contacts in Outlook and the same filled column F.

Selectors were captured against one specific machine. On a new machine, re-indicate the Outlook
and browser targets once.

---

## Input data

`Contacts.xlsx`, sheet `Sheet1`:

| A | B | C | D | E | F |
|---|---|---|---|---|---|
| First name | Last name | Email | Phone | Phone from Google | Handled at |

The sample file holds three rows, chosen so that all three decision branches fire. The number
of rows is not hard-coded anywhere — adding or removing rows requires no change to either
solution.

---

## Status

Both solutions are **complete and verified end to end**: three contacts created in Outlook,
three Job Title values written correctly, three timestamps written to column F, and the loop
terminating on its own at row 5. See [`docs/ROADMAP.md`](docs/ROADMAP.md).
