# Status and Roadmap

Honest status of the project.

**Both solutions are complete and verified end to end.** A full run of each produced three
contacts in Outlook with the correct name, email and phone, the three expected Job Title values
— one per decision branch — three timestamps in column F, and a clean self-termination at row 5.
No development work remains.

---

## Solution A — UI Automation

| Item | Status |
|---|---|
| `Use Application` targeting Excel with a generic wildcard selector | done |
| Five cell reads via Name Box + `Ctrl+Insert` + `Get From Clipboard` | done |
| `rowIndex` at Flowchart scope, default `2` | done |
| Composed cell addresses, `"A" & rowIndex.ToString` | done |
| Empty-row check + `Terminate Workflow` | done |
| Outlook contact card: name, email, phone | done |
| Job Title decision, three branches | done |
| Google search via constructed URL | done |
| Timestamp into column F, navigate-and-type in one action | done |
| Self-referencing `FlowStep` loop | done |

## Solution B — Excel Backend

| Item | Status |
|---|---|
| `Excel Application Scope` with relative workbook path | done |
| Five generic `Read Cell` calls, `"A" & rowIndex.ToString` | done |
| `rowIndex` at Flowchart scope, default `2` | done |
| Empty-row check + `Terminate Workflow` | done |
| Outlook contact card: name, email, phone | done |
| Job Title decision, three branches | done |
| Google search via constructed URL | done |
| `Invoke VBA` writing the timestamp | done |
| `Invoke VBA` placed before the `rowIndex + 1` assignment | done |
| Self-referencing `FlowStep` loop | done |

---

## Test plan

The two solutions are considered equivalent when, starting from the same input file:

1. Both create the same set of Outlook contacts, with the same name, email and phone.
2. Both write the same three Job Title values, one per branch.
3. Both fill column F for **every** data row, and only for data rows.
4. Both stop on their own at the end of the data, with no error.

All four have been verified against the three-row sample file.

Cases worth running as regression checks:

* A file with **one** data row.
* A file with **six** data rows — nothing in either solution should need to change.
* A file where the last data row is followed by a blank row, then more content below.

---

## Known limitations

These are properties of the current build, not defects:

* **The Google result page is not parsed.** The phone comparison uses column E, so the check is
  file-to-file rather than a real lookup. The browser leg demonstrates the interaction; it does
  not feed the decision.
* **Selectors were captured against one machine.** On a different machine the Outlook and browser
  targets need to be re-indicated once.
* **Solution A requires the laptop display only.** An external monitor over HDMI shifts the
  Outlook selectors and the run fails.
* **Solution B leaves a commented-out `Keyboard Shortcuts` activity** — the abandoned
  `Ctrl+Shift+C` approach, kept inside a `Comment Out` block as a record of the attempt. It has
  no effect on execution.

---

## Possible extensions

* Read the actual phone number off the Google results page instead of using column E, so the
  comparison becomes a real lookup. This is the single change that would most increase the
  project's value.
* Move the hard-coded Job Title strings into variables at the top of each workflow.
* Log each processed row to the Output panel for traceability.
* Wrap the per-contact sequence in a `Try Catch` so a single bad row is skipped and logged
  instead of ending the run.
* Align the Google step's position in Solution A with Solution B — before the decision rather
  than after the save — so the two sequences read identically side by side.
