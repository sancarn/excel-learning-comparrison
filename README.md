# Excel Learning Comparison

A side-by-side comparison of SheetTutor, Cell by Cell, The Work Gym, FormulaStreak, Nail Excel and Nexalys. It covers pricing, teaching style, gamification and how closely the practice sheets reproduce working in desktop Excel.

Open [index.html](index.html) for the homepage or [comparison.html](comparison.html) for the full matrix. Select a feature name to see the evidence for each site. Both pages run directly from disk without a build or dependencies.

The pricing, feature ratings and source links live in [comparison.js](comparison.js). The simulator and formula section uses [formula-data.js](formula-data.js) for function inventories and lesson links. Its lookup covers the 521 names in Microsoft's alphabetical index and six additional names, including Python in Excel (`PY`).

## Reproduce the Nexalys benchmark

The [weekend expenses exercise](https://learn.nexalys.app/en/exercise?e=split-expenses) was tested as a guest in Chromium 148 on Windows on 31 December 2026. Use **+** beside the sheet tabs and enter the [practice data](exercises/formula-editing.csv) in A1:B5 on a new sheet. Keep the first range as plain cells. **Data → Get Data → From File → From Text/CSV** creates a table automatically. Start each header-menu sequence from a single cell so a previous whole-row selection cannot affect a column command.

Use E2 for the formula-bar tests below. Drag over the exact characters with the mouse for the two replacement checks. Shift+Right can insert worksheet references while editing. For each table growth test, start with a fresh sheet and use **Insert → Table** with headers. Rename the first table to `Sales` on **Table Design** and use the assigned names for subsequent tables. The automated Ctrl+T check sent the key directly to the grid.

To check the function inventory, open the exercise and read the keys of the live worksheet registry in the browser console. Compare the distinct names with `excelFunctionIndex`. Registration alone does not verify every calculation.

```js
const workbook = document.querySelector("#nxw-spreadsheet").ej2_instances[0];
const functions = workbook.workbookFormulaModule.calculateInstance.getLibraryFormulas();
console.log([...functions.keys()].sort());
```

The gesture and formula checks need no submission. The separate grading check uses one of the free exercises. On the original exercise sheet enter `120` in B4, `600` in B7 and `=B7/B8` in B9. Submit, choose **Back to my work** and replace only B7 with `=SUM(B2:B6)`. Compare the marks for the two identical totals.

## Rerun the worksheet gesture checks

Under **Simulator & formulas**, expand **UI fidelity** to see the eight row and column context-menu commands and eleven selection and copy gestures that contribute to each worksheet’s score. Each case shows the expected result alongside the observation for each worksheet. A match earns one point. Failures and confirmed unavailable commands earn zero. Untested cases stay outside the denominator. The [gesture records](exercises/worksheet-gestures.js) supply the scores, dates and worksheet links.

1. Start a disposable worksheet in a desktop browser. For the playgrounds, import the [practice CSV](exercises/formula-editing.csv). Right-click row 2, insert above it and delete the inserted row. Check that the original data moves down and back up. Hide row 2, select headers 1 through 3 and use the header menu to restore it. Repeat on column B using A and C as the surrounding headers. If Insert fails, test Delete on a fresh sheet with data in row 3 or column C and check that it moves to row 2 or column B. If another control can hide a row or column, use it to set up the Unhide test.
2. Start each selection gesture with a single cell active. Drag row header 6 up to 3, then start again and drag 6 down to 10. On a six-row sheet use 3 down to 6. Test column D to B and B to D independently. Verify that the selection includes both endpoints and every intervening **whole** row or column. Repeat each drag in a fresh formula-bar draft starting with `=` in E2. Inspect the reference before pressing Escape. These four editing results appear under **Formula editing fidelity → Worksheet references**.
3. For Ctrl+A, separate two populated blocks with a blank row or column. In the playground CSV, put a control value in D1, click B2 and press Ctrl+A once. Expect A1:B5. SheetTutor’s SUMIFS worksheet already has separate order and criteria blocks. In FormulaStreak’s first lesson, clear D1 to separate Basket from the bakery data. In Nail Excel, use B7 on the Coffee Cart **Summary** sheet.
4. For copy feedback, drag over a two-by-two range and press Ctrl+C. Look for moving dashes **before clicking anywhere else**. Then drag over a separate two-by-two range and check that the original source still has a dashed outline. Score the timing and persistence independently.

## Rerun the formula-editing exercise

Open **Formula editing fidelity** immediately below **Formula IntelliSense** in the [comparison](comparison.html). Expand **Worksheet references**, **Excel tables** or **Worksheet selection** to see each gesture, the expected Excel behavior, and each simulator’s result. The [case list and result records](exercises/formula-editing.js) supply both the checklist and the score.

1. Start a disposable workbook in the linked worksheet on a desktop browser. For an Excel control, use desktop Excel with A1 references, formula autocomplete, table-name references, automatic table expansion and calculated-column fill enabled. The desktop control on 30 November 2026 confirmed that double-clicking the colon selected all of `A:A`, then clicking B2 replaced the selection and preserved the criterion.
2. For worksheet-reference cases, start with plain cells. Use the formula bar in a cell outside the test ranges and row 1, such as E2. FormulaStreak’s **Your first formula** lesson allows editing E2 with its existing sample data. Run each gesture on a fresh draft. Inspect the literal formula, highlighted characters, active cell and viewport before pressing Escape. For text-selection cases, Home, Right and Shift+Right let you select the exact characters independently of double-click support. For the union case, hold Ctrl from the start of the second drag until after releasing the mouse. For the intersection case, use a populated A2 and compare the calculated result with its value if the draft matches.
3. For table cases, import [the practice CSV](exercises/formula-editing.csv) or enter its values in A1:B5. Create a table named `Sales` with headers. If the app assigns a different name, substitute its actual name. As a separate engine check, type `=SUM(Sales[Units])` outside the table and record whether it returns **14**. Record column-name suggestions and pointer-generated references independently.
4. Restore the original table before each growth check. For the current-row and fill checks, create the table over A1:C5 with `Amount` in C1 and C2:C5 blank. This lets you test calculated columns even when automatic column expansion fails. For a claimed fill, inspect the formula in C3 as well as the visible values.
5. For the row-clear case, use two adjacent populated rows and leave a populated row outside the selection as a control. Confirm that the selection spans both full rows before pressing Delete. Check which populated cells cleared and whether the control row kept its original contents and position.
6. Record the four directional header drags under the site's `references` in [worksheet-gestures.js](exercises/worksheet-gestures.js). Update the other cases in [formula-editing.js](exercises/formula-editing.js). Include the date, workspace and observed outcome for each run. Record later checks with their own dates and worksheet links in the follow-up records. If editor surfaces or input sequences disagree, record both and score the gesture specified in the case. Preserve previous runs in version control. To add another simulator, use the same case IDs and supply its worksheet link in the site profile.

The score is the percentage of scored gestures that matched Excel, rounded to the nearest whole percent. Each pass earns one point. Failures and confirmed unavailable gestures earn zero. A missing observation is **Untested** and stays out of the denominator. The expanded row shows subtotals for worksheet references, tables and worksheet selection. The typed-reference engine check is reported separately. SheetTutor has spot checks only and has no overall fidelity score.
