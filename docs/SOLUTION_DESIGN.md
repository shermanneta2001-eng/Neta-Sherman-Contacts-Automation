# Solution Design

This document describes the algorithm both solutions implement, the loop mechanism, what is
specific to each of the two implementations, and the problems that shaped the final build.

---

## 1. The algorithm

```
rowIndex = 2                       ' row 1 is the header

REPEAT
    firstName   = read cell A[rowIndex]
    lastName    = read cell B[rowIndex]
    email       = read cell C[rowIndex]
    phone       = read cell D[rowIndex]
    googlePhone = read cell E[rowIndex]

    IF firstName is empty THEN
        Terminate Workflow           ' no more records
    END IF

    open a new contact card in Outlook
    type full name  = firstName + " " + lastName
    type email
    type phone

    open a Google search for "firstName lastName"

    IF googlePhone is empty THEN
        jobTitle = "לא קיים בגוגל"
    ELSE IF phone = googlePhone THEN
        jobTitle = "הטלפון בגוגל תואם"
    ELSE
        jobTitle = "הטלפון בגוגל אינו תואם"
    END IF

    type jobTitle into the Job Title field
    save and close the card

    write the current date and time into cell F[rowIndex]

    rowIndex = rowIndex + 1
END REPEAT
```

The block appears **exactly once** in each workflow. Nothing in it refers to a specific row, a
specific contact, or a specific number of records.

---

## 2. The loop, without a loop activity

`While`, `Do While` and `For Each` were excluded by design, so iteration is expressed at the
**Flowchart** level instead of the activity level:

* The workflow root is a `Flowchart`.
* `Start` points at a single `FlowStep` that contains the entire per-contact sequence.
* That `FlowStep` points **back to itself** (`FlowStep.Next` → the same node).

That is a real loop: the flow re-enters the same node indefinitely. Three things make it
terminate and make it correct:

1. **`rowIndex` is declared at Flowchart scope**, not inside the sequence. A variable scoped to
   the sequence would be re-initialised on every entry and the loop would read row 2 forever.
2. **`Assign: rowIndex = rowIndex + 1`** at the end of each pass advances the cursor. It is the
   last activity in the pass, after the timestamp is written.
3. **`If String.IsNullOrWhiteSpace(firstName) → Terminate Workflow`** is the exit condition. It
   sits immediately after the five reads, so an empty row ends the run before any contact is
   created and before anything is written back to the file.

Cell addresses are composed, never literal:

```vb
"A" & rowIndex.ToString
```

A useful way to read this design: the `Flowchart` is the loop construct, the `FlowStep` is the
loop body, `rowIndex` is the loop variable, and `Terminate Workflow` is the break. Everything a
`While` would have given is present — it is just spelled out one level lower.

---

## 3. Solution A — UI Automation

Excel is open on screen and is treated as an application with no API. Everything is done the way
a person would do it.

### 3.1 Reading one cell

| Step | Activity | Detail |
|---|---|---|
| 1 | `Type Into` | targets the Excel **Name Box** and types `"A" & rowIndex.ToString & "[k(enter)]"`, which jumps the selection to the cell |
| 2 | `Keyboard Shortcuts` | `Ctrl+Insert`, with `DelayBefore = 1` |
| 3 | `Get From Clipboard` | stores the value into a variable |

Repeated for columns A through E — five identical triplets, differing only in the column letter.

### 3.2 Writing the timestamp

The same idea in reverse, but compressed into **a single `Type Into`** that navigates and types
in one action:

```vb
"F" & rowIndex.ToString & "[k(enter)]" & DateTime.Now.ToString & "[k(enter)]"
```

The first `[k(enter)]` commits the Name Box and lands the selection on the target cell; the
second commits the typed value.

### 3.3 Problems that shaped this solution

* **`Ctrl+C` never reached Excel.** It arrived as a lone `c`, which overwrote the cell contents.
  Replaced with **`Ctrl+Insert`** in all five read actions. This is the single most important
  fix in Solution A.
* **The clipboard is asynchronous.** `DelayBefore = 1` on the copy makes the read reliable;
  without it `Get From Clipboard` intermittently returns the previous value or nothing.
* **Copying a single cell appends a newline.** Every value therefore gets `.Trim()` applied where
  it is used — in the full name, in the comparisons, and in the emptiness check. Without it,
  `phone = googlePhone` never matches.
* **A `Type Into` indicated on one specific cell breaks on the next row.** The activity
  remembers the cell it was indicated against, so it fails the moment the loop advances. Solved
  by the combined navigate-and-type expression above, which addresses the cell through the Name
  Box rather than through a selector.
* **Excel window titles change** (Protected View, file name). The window selector is kept
  generic — `title='*Contacts.xlsx*'` — rather than matching a full title.

---

## 4. Solution B — Excel Backend

Excel stays closed. The same per-contact logic runs, but the Excel layer is replaced.

### 4.1 Reading

A single `Excel Application Scope` wraps the work. Each value comes from a `Read Cell` on
`Sheet1` with the same composed address, `"A" & rowIndex.ToString`. The workbook path is
**relative** (`Contacts.xlsx`), so the project runs from any folder.

### 4.2 Writing

`Write Cell` was excluded, so the timestamp is written by a VBA macro invoked from the workflow.
`WriteDate.txt` holds:

```vb
Function WriteDate(rowNum As String) As String
    ThisWorkbook.Sheets("Sheet1").Range("F" & rowNum).Value = Now
    WriteDate = "ok"
End Function
```

`Invoke VBA` receives three things:

| Property | Value |
|---|---|
| `CodeFilePath` | `WriteDate.txt` |
| `EntryMethodName` | `WriteDate` |
| `EntryMethodParameters` | `New List(Of String) From {rowIndex.ToString}` |

The row number is passed in as a parameter rather than baked into the macro, which is what keeps
the macro generic too. The function returns `"ok"` into an output variable — not used by the
logic, but it makes a failed invocation visible immediately during debugging.

Two placement rules, both learned the hard way:

* `Invoke VBA` must sit **inside** the `Excel Application Scope`.
* It must sit **before** the `rowIndex = rowIndex + 1` assignment — otherwise the timestamp
  lands one row too low.

**Requirement:** Excel must have *Trust access to the VBA project object model* enabled
(File → Options → Trust Center → Trust Center Settings → Macro Settings).

---

## 5. Outlook and Google — shared by both solutions

### 5.1 Opening the card

The card is opened by a `Click` on the **"איש קשר חדש"** button in the Outlook ribbon.
`Ctrl+Shift+C` was tried first and did not reach the application reliably; the click is
deterministic and needs no timing assumptions. Outlook must already be on the People view.

### 5.2 Targeting the card

The card window **title changes the moment the name is typed** — it starts as *Untitled* and
becomes *\<name\> - Contact*. Any selector matching the full title breaks from the second field
onwards, so the card is targeted with a wildcard title.

### 5.3 The Job Title field

Reached with a `Click` and filled with `Type Into`. An **anchor** is used, so the field is
identified by its neighbouring label rather than by screen position. This pattern — target is
the input field, anchor is the adjacent label — is what made the duplicate-looking fields on the
card addressable at all.

### 5.4 Google

The search is not typed into the search box. The URL is constructed directly and handed to
`Use Browser`:

```vb
"https://www.google.com/search?q=" & Uri.EscapeDataString(firstName.Trim() & " " & lastName.Trim())
```

with `Open = Always`. Typing into the Google search box was the longest-running failure in the
project — the box is a moving target across page states, and the URL removes the interaction
entirely.

The results page is deliberately **not parsed**. The comparison uses the value already present in
column E. The Google step is therefore a demonstration of the browser leg of the process, not a
data source — see the extensions list in `ROADMAP.md`.

Because of that, the Google step's position in the sequence does not affect the result. In
Solution B it runs before the decision; in Solution A it runs immediately after the card is
saved. Both produce identical output.

---

## 6. Environment notes

* The **UiPath Browser Automation extension** must be enabled in `chrome://extensions` for
  selector-based targeting to work at all.
* The **Application path field** in every `Use Application` activity is deliberately **empty**.
  A populated path makes UiPath launch a new instance instead of attaching to the one already
  open.
* **An external monitor over HDMI breaks the Outlook selectors.** Runs are done on the laptop
  screen only.
* Runs use **Debug File (F6)**, not Run, and the mouse and keyboard are left alone for the
  duration.

---

## 7. Why two solutions

Presented as a comparison rather than as duplicated work:

* **Solution A** is the universal fallback. It works against anything a human can operate,
  including legacy applications with no interface to program against. The cost is fragility: it
  depends on window titles, screen state, focus and timing. Nearly every problem listed in
  section 3.3 is a problem that simply does not exist in Solution B.
* **Solution B** is the preferred approach whenever the data layer is reachable directly. It is
  faster, has no timing assumptions, and does not care whether anything is visible on screen.
  The cost is that it only exists when the format cooperates — and it still needs Solution A's
  techniques for the Outlook half of the process, which has no data layer to reach.

Building both, against the same specification and the same expected output, is what makes the
trade-off concrete instead of theoretical.
