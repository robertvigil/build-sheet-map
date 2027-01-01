/**
 * Excel Office Scripts - Build Sheet Map
 * This script examines all sheets in a workbook and determines
 * which sheets are linked to other sheets based on formulas.
 *
 * The "All Sheets" Category and Comments columns are kept: on the next run they are carried
 * over to the rebuilt report, matched by sheet name (notes for sheets that no longer exist
 * are skipped and listed in the log). Rows are ordered by Category, then tab order.
 *
 * Self-test: Run in an empty workbook (just "Sheet1", no data) to
 * automatically create test fixtures, run the analysis, and verify results.
 */

function main(workbook: ExcelScript.Workbook) {
    // Output sheet name, and the name the previous report is parked under while the new one
    // is built (both excluded from analysis)
    const outputSheetName = "Sheet Map";
    const backupSheetName = "Sheet Map (prev)";

    // Self-test mode: if the workbook has only "Sheet1", create test fixtures
    const isTestMode = detectTestMode(workbook);
    if (isTestMode) {
        setupTestWorkbook(workbook);
    }

    // Persistent Category / Comments: park the previous report as a backup and read those
    // columns. The backup is only deleted once the new report has them, so if the script fails
    // part-way, they survive on the backup and the next run picks them up from there.
    const previousNotes = parkPreviousReport(workbook, outputSheetName, backupSheetName);

    // Get all worksheets, excluding the report sheets
    const allSheets = workbook.getWorksheets();
    const sheets = allSheets.filter(s => s.getName() !== outputSheetName && s.getName() !== backupSheetName);
    const sheetNames = new Set(sheets.map(s => s.getName()));

    // Track which sheets are hidden and their tab order position
    const hiddenSheets = new Set<string>();
    const sheetOrder = new Map<string, number>();
    for (let i = 0; i < sheets.length; i++) {
        const sheet = sheets[i];
        const name = sheet.getName();
        sheetOrder.set(name, i);
        const visibility = sheet.getVisibility();
        if (visibility === ExcelScript.SheetVisibility.hidden ||
            visibility === ExcelScript.SheetVisibility.veryHidden) {
            hiddenSheets.add(name);
        }
    }

    // Helper to format sheet name with hidden indicator
    const formatSheetName = (name: string): string => {
        return hiddenSheets.has(name) ? `${name} (hidden)` : name;
    };

    // Map to store relationships: sourceSheet -> Set of targetSheets it references
    const relationships: Map<string, Map<string, Set<string>>> = new Map();

    // Map to store external workbook references: sourceSheet -> Map of externalRef -> cells
    const externalReferences: Map<string, Map<string, Set<string>>> = new Map();

    // Map of external workbook file name -> the directory path Excel wrote into the formula.
    // Used to turn the "External" column into a clickable link. Excel only includes the path
    // when the source workbook is CLOSED; with it open the formula is just "[Book.xlsx]" and
    // the entry stays empty, in which case that cell is left as plain text.
    const externalWorkbookPaths: Map<string, string> = new Map();

    // Regular expression to match sheet references in formulas
    // Matches patterns like: 'Sheet Name'!A1, Sheet1!A1, 'Sheet Name'!A1:B10
    // Handles escaped single quotes in sheet names (e.g., 'It''s a sheet'!)
    const sheetRefPattern = /'((?:[^']|'')+)'!|([A-Za-z_][A-Za-z0-9_]*)!/g;

    // Regular expression to match external workbook references
    // Matches patterns like:
    //   '[Workbook.xlsx]Sheet1'!A1 (quoted, no path — source workbook is open)
    //   'C:\Path\[Workbook.xlsx]Sheet1'!A1 (quoted with full path — source is closed)
    //   'S:\Folder\[Workbook.xlsx]Sheet1'!A1 (network drive, same shape)
    //   [Book1]Sheet1!A1 (unquoted simple reference)
    //
    // Group 1 is the directory path preceding "[", which Excel writes only when the source
    // workbook is closed. It is captured (not skipped) so the External column can be linked.
    const externalRefPatternQuoted = /'([^']*)\[([^\]]+)\]([^']*)'/g;
    // The unquoted form never carries a path — quoting is required once a path is present.
    const externalRefPatternUnquoted = /\[([^\]]+)\]([A-Za-z0-9_]+)!/g;

    // Analyze each sheet
    for (const sheet of sheets) {
        const sheetName = sheet.getName();

        // Get the used range (try valuesOnly first to avoid huge formatting-only ranges)
        let usedRange = sheet.getUsedRange(true);
        if (!usedRange) {
            usedRange = sheet.getUsedRange();
        }
        if (!usedRange) continue;

        // Get all formulas in the used range
        let formulas = usedRange.getFormulas();
        if (!formulas) {
            // Fallback: if valuesOnly wasn't used above, try it now
            const fallbackRange = sheet.getUsedRange(true);
            if (fallbackRange) {
                formulas = fallbackRange.getFormulas();
                if (formulas) {
                    usedRange = fallbackRange;
                }
            }
            if (!formulas) {
                console.log(`Warning: Could not read formulas from sheet "${sheetName}" - skipping`);
                continue;
            }
        }
        const address = usedRange.getAddress();

        // Parse starting cell for reference tracking
        const rangeMatch = address.match(/!([A-Z]+)(\d+)/);
        const startCol = rangeMatch ? columnToIndex(rangeMatch[1]) : 0;
        const startRow = rangeMatch ? parseInt(rangeMatch[2]) - 1 : 0;

        // Examine each cell's formula
        for (let row = 0; row < formulas.length; row++) {
            for (let col = 0; col < formulas[row].length; col++) {
                const formula = formulas[row][col];
                if (typeof formula !== 'string' || !formula.startsWith('=')) continue;

                // Find all sheet references in the formula
                let match: RegExpExecArray | null;
                const localPattern = new RegExp(sheetRefPattern.source, 'g');

                // First, check for external workbook references (both quoted and unquoted)
                let extMatch: RegExpExecArray | null;
                const extPatternQuoted = new RegExp(externalRefPatternQuoted.source, 'g');
                const extPatternUnquoted = new RegExp(externalRefPatternUnquoted.source, 'g');

                // Helper function to add external reference
                const addExternalRef = (workbookName: string, sheetInWorkbook: string, pathPrefix: string) => {
                    const externalRef = `[${workbookName}]${sheetInWorkbook}`;

                    // Remember the first non-empty path seen for this workbook. Different
                    // formulas may or may not carry it depending on open/closed state, so
                    // one sighting anywhere in the workbook is enough to build the link.
                    if (pathPrefix && !externalWorkbookPaths.has(workbookName)) {
                        externalWorkbookPaths.set(workbookName, pathPrefix);
                    }

                    // Initialize maps if needed
                    if (!externalReferences.has(sheetName)) {
                        externalReferences.set(sheetName, new Map());
                    }
                    const extRefs = externalReferences.get(sheetName)!;

                    if (!extRefs.has(externalRef)) {
                        extRefs.set(externalRef, new Set());
                    }

                    // Store the cell location of this reference
                    const cellAddress = indexToColumn(startCol + col) + (startRow + row + 1);
                    extRefs.get(externalRef)!.add(cellAddress);
                };

                // Check quoted external references (e.g., '[Workbook.xlsx]Sheet1'!A1)
                // Groups: 1 = path prefix (may be empty), 2 = workbook name, 3 = sheet
                while ((extMatch = extPatternQuoted.exec(formula)) !== null) {
                    addExternalRef(extMatch[2], extMatch[3], extMatch[1]);
                }

                // Check unquoted external references (e.g., [Book1]Sheet1!A1) — never pathed
                while ((extMatch = extPatternUnquoted.exec(formula)) !== null) {
                    addExternalRef(extMatch[1], extMatch[2], "");
                }

                // Then check for internal sheet references
                while ((match = localPattern.exec(formula)) !== null) {
                    // Get the referenced sheet name (either from quoted or unquoted match)
                    // Unescape doubled single quotes (Excel's escape for ' in sheet names)
                    const referencedSheet = match[1] ? match[1].replace(/''/g, "'") : match[2];

                    // Skip if it contains '[' - it's an external reference already handled
                    if (referencedSheet.includes('[')) continue;

                    // Validate it's an actual sheet in this workbook
                    if (!sheetNames.has(referencedSheet)) continue;
                    if (referencedSheet === sheetName) continue; // Skip self-references

                    // Initialize maps if needed
                    if (!relationships.has(sheetName)) {
                        relationships.set(sheetName, new Map());
                    }
                    const sheetRefs = relationships.get(sheetName)!;

                    if (!sheetRefs.has(referencedSheet)) {
                        sheetRefs.set(referencedSheet, new Set());
                    }

                    // Store the cell location of this reference
                    const cellAddress = indexToColumn(startCol + col) + (startRow + row + 1);
                    sheetRefs.get(referencedSheet)!.add(cellAddress);
                }
            }
        }
    }

    // Create the output sheet (any previous one was renamed to the backup by parkPreviousReport)
    let outputSheet = workbook.getWorksheet(outputSheetName);
    if (outputSheet) {
        outputSheet.delete();
    }
    outputSheet = workbook.addWorksheet(outputSheetName);

    // Layout, top to bottom:
    //   All Sheets              - every sheet with Precedents / Dependents / Hidden checkboxes
    //   Cross-Sheet References  - one row per source -> target pair
    //   Sheets with No References
    //   Summary

    // Build combined output data (internal + external).
    // Columns 0-4 are written to the sheet; column 5 carries the first referencing cell,
    // used only to aim the "Source Sheet" hyperlink, and is sliced off before setValues.
    const outputData: (string | number)[][] = [];

    // Process internal relationships
    relationships.forEach((targetMap, sourceSheet) => {
        targetMap.forEach((cells, targetSheet) => {
            const cellArray = Array.from(cells);
            const sampleCells = cellArray.slice(0, 5).join(", ") +
                (cellArray.length > 5 ? ` (+${cellArray.length - 5} more)` : "");

            outputData.push([
                formatSheetName(sourceSheet),
                formatSheetName(targetSheet),
                "",  // Blank for internal references
                cells.size,
                sampleCells,
                cellArray[0]  // first referencing cell (hyperlink target, not written)
            ]);
        });
    });

    // Process external references
    externalReferences.forEach((targetMap, sourceSheet) => {
        targetMap.forEach((cells, externalRef) => {
            const cellArray = Array.from(cells);
            const sampleCells = cellArray.slice(0, 5).join(", ") +
                (cellArray.length > 5 ? ` (+${cellArray.length - 5} more)` : "");

            // Parse external reference to separate workbook and sheet
            const extMatch = externalRef.match(/\[([^\]]+)\](.+)/);
            const workbookName = extMatch ? extMatch[1] : externalRef;
            const sheetInWorkbook = extMatch ? extMatch[2] : "";

            outputData.push([
                formatSheetName(sourceSheet),
                sheetInWorkbook,
                workbookName,
                cells.size,
                sampleCells,
                cellArray[0]  // first referencing cell (hyperlink target, not written)
            ]);
        });
    });

    // Helper to extract original sheet name (strip " (hidden)" suffix)
    const getOriginalName = (displayName: string): string => {
        return displayName.replace(/ \(hidden\)$/, "");
    };

    // Build an Excel document reference for an internal sheet, e.g. 'Bob''s Report'!A1.
    // Always quoted (legal even when unnecessary) and apostrophes doubled, which is
    // Excel's escape for ' inside a sheet name.
    const sheetRef = (sheetName: string, cell: string): string => {
        return `'${sheetName.replace(/'/g, "''")}'!${cell}`;
    };

    // Non-optional alias: `outputSheet` is a `let` initialised from getWorksheet(), which
    // returns `Worksheet | undefined`. TypeScript discards that narrowing inside closures,
    // so capture it as a const here — after it has definitely been assigned.
    const report = outputSheet;

    // Link a cell to an internal sheet. Hidden sheets are deliberately left unlinked —
    // Excel cannot navigate to a sheet it will not display, so the link would be dead.
    //
    // setHyperlink() applies Excel's built-in "Hyperlink" cell style, which forces the
    // font blue. That reads as noise in a dense report, so the colour is reset straight
    // afterwards (order matters — the style would otherwise win). The underline is left
    // alone as the remaining "this is clickable" affordance.
    const linkFontColor = "#000000";

    // Link a cell to an external workbook, optionally landing on a specific sheet inside
    // it (Excel's Address + SubAddress pair). Returns false when no path was recovered
    // for that workbook, in which case the cell is deliberately left as plain text —
    // a wrong link is worse than no link.
    //
    // NOTE: the path comes from the formula text, not from workbook.getLinkedWorkbooks().
    // That API is web-only; referencing it at all makes the whole script refuse to run in
    // Excel for Windows with "This script currently must be run on Excel for the web."
    const linkToExternal = (cellAddress: string, workbookName: string, sheetInWorkbook: string, displayText: string): boolean => {
        const dir = externalWorkbookPaths.get(workbookName);
        if (!dir) return false;
        // Excel writes the trailing separator, but don't rely on it.
        const sep = /[\\/]$/.test(dir) ? "" : "\\";
        const url = `${dir}${sep}${workbookName}`;
        const cell = report.getRange(cellAddress);
        const hyperlink: ExcelScript.RangeHyperlink = {
            address: url,
            textToDisplay: displayText,
            screenTip: sheetInWorkbook
                ? `Open ${workbookName} at ${sheetInWorkbook}`
                : `Open ${workbookName}`
        };
        if (sheetInWorkbook) {
            hyperlink.documentReference = sheetRef(sheetInWorkbook, "A1");
        }
        cell.setHyperlink(hyperlink);
        cell.getFormat().getFont().setColor(linkFontColor);
        return true;
    };

    const linkToSheet = (cellAddress: string, targetSheet: string, targetCell: string, displayText: string) => {
        if (hiddenSheets.has(targetSheet)) return;
        const cell = report.getRange(cellAddress);
        cell.setHyperlink({
            documentReference: sheetRef(targetSheet, targetCell),
            textToDisplay: displayText,
            screenTip: `Go to ${targetSheet}!${targetCell}`
        });
        cell.getFormat().getFont().setColor(linkFontColor);
    };

    // Sort by source sheet tab order, then by external (blanks first), then target tab order
    outputData.sort((a, b) => {
        const sourceA = getOriginalName(String(a[0]));
        const sourceB = getOriginalName(String(b[0]));
        const sourceOrderA = sheetOrder.get(sourceA) ?? 999;
        const sourceOrderB = sheetOrder.get(sourceB) ?? 999;
        if (sourceOrderA !== sourceOrderB) return sourceOrderA - sourceOrderB;
        // Sort internal (blank external) before external
        const extA = String(a[2]);
        const extB = String(b[2]);
        if (extA === "" && extB !== "") return -1;
        if (extA !== "" && extB === "") return 1;
        if (extA !== extB) return extA.localeCompare(extB);
        // Sort target by tab order (external targets won't be in sheetOrder, sort alphabetically)
        const targetA = getOriginalName(String(a[1]));
        const targetB = getOriginalName(String(b[1]));
        const targetOrderA = sheetOrder.get(targetA) ?? 999;
        const targetOrderB = sheetOrder.get(targetB) ?? 999;
        if (targetOrderA !== targetOrderB) return targetOrderA - targetOrderB;
        return targetA.localeCompare(targetB);
    });

    // Track which external workbooks we could and could not turn into links, so an
    // unresolvable one is reported rather than just silently rendering as plain text.
    const resolvedExternalWorkbooks = new Set<string>();
    const unresolvedExternalWorkbooks = new Set<string>();

    // Which sheets point out, which are pointed at (used by All Sheets, No References, Summary)
    const sheetsWithOutgoing = new Set(relationships.keys());
    const sheetsWithExternalOutgoing = new Set(externalReferences.keys());
    const sheetsWithIncoming = new Set<string>();
    relationships.forEach((targetMap) => {
        targetMap.forEach((_, targetSheet) => {
            sheetsWithIncoming.add(targetSheet);
        });
    });

    // Bold 14pt section title
    const writeTitle = (row: number, text: string) => {
        const cell = report.getRange(`A${row}`);
        cell.setValue(text);
        cell.getFormat().getFont().setBold(true);
        cell.getFormat().getFont().setSize(14);
    };

    // --- All Sheets: every sheet in tab order with three checkboxes ---
    //   Precedents - this sheet's formulas pull from another sheet or an external workbook
    //   Dependents - another sheet in this workbook pulls from this sheet
    //   Hidden     - hidden or very hidden
    // Names are shown without the " (hidden)" suffix, since the Hidden column carries it.
    let currentRow = 1;
    writeTitle(currentRow, "All Sheets");
    currentRow++;

    const allHeaderRange = outputSheet.getRange(`A${currentRow}:F${currentRow}`);
    allHeaderRange.setValues([["Sheet", "Precedents", "Dependents", "Hidden", "Category", "Comments"]]);
    allHeaderRange.getFormat().getFont().setBold(true);
    allHeaderRange.getFormat().getFill().setColor("#4472C4");
    allHeaderRange.getFormat().getFont().setColor("#FFFFFF");
    currentRow++;

    if (sheets.length > 0) {
        // Rows are ordered by Category (A-Z, case-insensitive; uncategorised sheets last),
        // then by tab order. Category and Comments are carried over from the previous report,
        // matched by sheet name; notes for sheets that no longer exist are skipped (and listed
        // in the log at the end).
        const categoryOf = (name: string): string => {
            const saved = previousNotes.get(name);
            return saved ? String(saved.category) : "";
        };
        const ordered = sheets.map(s => s.getName()).sort((a, b) => {
            const ca = categoryOf(a).toLowerCase();
            const cb = categoryOf(b).toLowerCase();
            if (ca !== cb) {
                if (ca === "") return 1;
                if (cb === "") return -1;
                return ca.localeCompare(cb);
            }
            return (sheetOrder.get(a) ?? 0) - (sheetOrder.get(b) ?? 0);
        });

        const allData: (string | boolean)[][] = ordered.map(name => [
            name,
            sheetsWithOutgoing.has(name) || sheetsWithExternalOutgoing.has(name),
            sheetsWithIncoming.has(name),
            hiddenSheets.has(name)
        ]);
        const lastRow = currentRow + allData.length - 1;
        outputSheet.getRange(`A${currentRow}:D${lastRow}`).setValues(allData);

        // TRUE/FALSE cells become checkboxes
        outputSheet.getRange(`B${currentRow}:D${lastRow}`)
            .setControl({ type: ExcelScript.CellControlType.checkbox });
        outputSheet.getRange(`B${currentRow - 1}:D${lastRow}`).getFormat()
            .setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

        const noteValues: (string | number | boolean)[][] = ordered.map(name => {
            const saved = previousNotes.get(name);
            return saved ? [saved.category, saved.comment] : ["", ""];
        });
        outputSheet.getRange(`E${currentRow}:F${lastRow}`).setValues(noteValues);

        for (let i = 0; i < allData.length; i++) {
            const name = String(allData[i][0]);
            if (i % 2 === 0) {
                outputSheet.getRange(`A${currentRow + i}:F${currentRow + i}`)
                    .getFormat().getFill().setColor("#D6DCE5");
            }
            if (hiddenSheets.has(name)) {
                outputSheet.getRange(`A${currentRow + i}`).getFormat().getFont().setItalic(true);
            }
            linkToSheet(`A${currentRow + i}`, name, "A1", name);
        }
        currentRow = lastRow + 1;
    }

    // --- Cross-Sheet References: one row per source -> target pair ---
    currentRow += 2;
    writeTitle(currentRow, "Cross-Sheet References");
    currentRow++;

    const headerRange = outputSheet.getRange(`A${currentRow}:E${currentRow}`);
    headerRange.setValues([[
        "Source Sheet",
        "Target Sheet",
        "External",
        "Reference Count",
        "Sample Cells (up to 5)"
    ]]);
    headerRange.getFormat().getFont().setBold(true);
    headerRange.getFormat().getFill().setColor("#4472C4");
    headerRange.getFormat().getFont().setColor("#FFFFFF");
    currentRow++;

    // Write data if we have any
    const dataStart = currentRow;
    if (outputData.length > 0) {
        const dataRange = outputSheet.getRange(`A${dataStart}:E${dataStart + outputData.length - 1}`);
        dataRange.setValues(outputData.map(row => row.slice(0, 5)));

        // Add alternating row colors, with different color for external refs
        // Also apply italic formatting to rows involving hidden sheets
        for (let i = 0; i < outputData.length; i++) {
            const r = dataStart + i;
            const isExternal = String(outputData[i][2]) !== "";
            const sourceHasHidden = String(outputData[i][0]).includes("(hidden)");
            const targetHasHidden = String(outputData[i][1]).includes("(hidden)");
            const rowRange = outputSheet.getRange(`A${r}:E${r}`);
            if (isExternal) {
                rowRange.getFormat().getFill().setColor(i % 2 === 0 ? "#FCE4D6" : "#FFF2E8");
            } else {
                if (i % 2 === 0) {
                    rowRange.getFormat().getFill().setColor("#D6DCE5");
                }
            }
            // Apply italic to cells with hidden sheet names
            if (sourceHasHidden) {
                outputSheet.getRange(`A${r}`).getFormat().getFont().setItalic(true);
            }
            if (targetHasHidden) {
                outputSheet.getRange(`B${r}`).getFormat().getFont().setItalic(true);
            }

            // Hyperlink the sheet names to the sheets themselves.
            // Source Sheet aims at the first cell that actually holds the reference, so
            // clicking lands on the formula rather than the top of the sheet.
            const sourceName = getOriginalName(String(outputData[i][0]));
            const firstCell = String(outputData[i][5]);
            linkToSheet(`A${r}`, sourceName, firstCell, String(outputData[i][0]));

            if (!isExternal) {
                // Internal target: a sheet in this workbook.
                const targetName = getOriginalName(String(outputData[i][1]));
                // A1, because we track where the reference is made, not where it points.
                linkToSheet(`B${r}`, targetName, "A1", String(outputData[i][1]));
            } else {
                // External target: open the other workbook, landing on the named sheet.
                const externalWorkbook = String(outputData[i][2]);
                const externalSheet = String(outputData[i][1]);
                linkToExternal(`B${r}`, externalWorkbook, externalSheet, externalSheet);
                // The External column links to the file itself — no sheet sub-address.
                if (linkToExternal(`C${r}`, externalWorkbook, "", externalWorkbook)) {
                    resolvedExternalWorkbooks.add(externalWorkbook);
                } else {
                    unresolvedExternalWorkbooks.add(externalWorkbook);
                }
            }
        }
        currentRow = dataStart + outputData.length;
    } else {
        outputSheet.getRange(`A${dataStart}`).setValue("No cross-sheet references found in this workbook.");
        currentRow = dataStart + 1;
    }

    // Count internal vs external for summary
    const internalCount = outputData.filter(row => String(row[2]) === "").length;
    const externalCount = outputData.filter(row => String(row[2]) !== "").length;

    // Build list of sheets with no references (neither outgoing nor incoming)
    const sheetsWithNoRefs: string[] = [];
    for (const sheet of sheets) {
        const name = sheet.getName();
        if (!sheetsWithOutgoing.has(name) &&
            !sheetsWithExternalOutgoing.has(name) &&
            !sheetsWithIncoming.has(name)) {
            sheetsWithNoRefs.push(name);
        }
    }

    // Add "Sheets with No References" section
    currentRow += 2;
    outputSheet.getRange(`A${currentRow}`).setValue("Sheets with No References");
    outputSheet.getRange(`A${currentRow}`).getFormat().getFont().setBold(true);
    outputSheet.getRange(`A${currentRow}`).getFormat().getFont().setSize(14);
    currentRow++;

    // Header for no-refs table
    const noRefsHeaderRange = outputSheet.getRange(`A${currentRow}`);
    noRefsHeaderRange.setValue("Sheet Name");
    noRefsHeaderRange.getFormat().getFont().setBold(true);
    noRefsHeaderRange.getFormat().getFill().setColor("#70AD47");
    noRefsHeaderRange.getFormat().getFont().setColor("#FFFFFF");
    currentRow++;

    if (sheetsWithNoRefs.length > 0) {
        const noRefsData = sheetsWithNoRefs.map(name => [formatSheetName(name)]);
        const noRefsRange = outputSheet.getRange(`A${currentRow}:A${currentRow + sheetsWithNoRefs.length - 1}`);
        noRefsRange.setValues(noRefsData);

        // Add alternating row colors and italic for hidden sheets
        for (let i = 0; i < sheetsWithNoRefs.length; i++) {
            const cellRange = outputSheet.getRange(`A${currentRow + i}`);
            if (i % 2 === 0) {
                cellRange.getFormat().getFill().setColor("#E2EFDA");
            }
            if (hiddenSheets.has(sheetsWithNoRefs[i])) {
                cellRange.getFormat().getFont().setItalic(true);
            }
            // Link these too, so every sheet name in the report behaves the same way
            linkToSheet(`A${currentRow + i}`, sheetsWithNoRefs[i], "A1",
                formatSheetName(sheetsWithNoRefs[i]));
        }
        currentRow += sheetsWithNoRefs.length;
    } else {
        outputSheet.getRange(`A${currentRow}`).setValue("All sheets have references.");
        currentRow++;
    }

    // Add summary section
    currentRow += 2;
    const summaryStartRow = currentRow;
    outputSheet.getRange(`A${summaryStartRow}`).setValue("Summary");
    outputSheet.getRange(`A${summaryStartRow}`).getFormat().getFont().setBold(true);
    outputSheet.getRange(`A${summaryStartRow}`).getFormat().getFont().setSize(14);

    // Count external workbooks referenced
    const externalWorkbooks = new Set<string>();
    externalReferences.forEach((targetMap) => {
        targetMap.forEach((_, externalRef) => {
            const match = externalRef.match(/\[([^\]]+)\]/);
            if (match) externalWorkbooks.add(match[1]);
        });
    });

    const summaryData = [
        ["Total sheets in workbook:", sheets.length],
        ["Hidden sheets:", hiddenSheets.size],
        ["Sheets with outgoing internal references:", sheetsWithOutgoing.size],
        ["Sheets being referenced internally:", sheetsWithIncoming.size],
        ["Sheets with external references:", sheetsWithExternalOutgoing.size],
        ["Sheets with no references:", sheetsWithNoRefs.length],
        ["Total internal relationships:", internalCount],
        ["External workbooks referenced:", externalWorkbooks.size],
        ["Total external relationships:", externalCount]
    ];

    outputSheet.getRange(`A${summaryStartRow + 1}:B${summaryStartRow + 9}`).setValues(summaryData);

    // Auto-fit columns
    outputSheet.getRange("A:F").getFormat().autofitColumns();

    // Notes for sheets that no longer exist (deleted, or renamed) were not carried over
    const droppedNotes = Array.from(previousNotes.keys()).filter(name => !sheetNames.has(name));
    if (previousNotes.size > 0) {
        console.log(`Category/comments carried over for ${previousNotes.size - droppedNotes.length} sheet(s)` +
            (droppedNotes.length > 0
                ? `; skipped for sheets that no longer exist: ${droppedNotes.join(", ")}`
                : ""));
    }

    // The new report is complete, so the parked previous report can go
    const backup = workbook.getWorksheet(backupSheetName);
    if (backup) {
        backup.delete();
    }

    // Move to the output sheet
    outputSheet.activate();

    console.log(`Analysis complete. Found ${internalCount} internal and ${externalCount} external cross-sheet relationships.`);

    // Report external link resolution. A workbook lands in the unresolved set when no
    // path could be recovered from any formula referencing it — which normally means that
    // workbook is currently OPEN, since Excel omits the path while a source file is open.
    // Closing it and re-running will usually resolve the link.
    if (externalCount > 0) {
        console.log(`External links: ${resolvedExternalWorkbooks.size} workbook(s) resolved to a clickable link, ${unresolvedExternalWorkbooks.size} unresolved.`);
        if (unresolvedExternalWorkbooks.size > 0) {
            console.log(`  No path in the formulas, so left as plain text: ${Array.from(unresolvedExternalWorkbooks).join(", ")}`);
            console.log(`  (Excel omits the path while a source workbook is open — close it and re-run.)`);
        }
    }

    // If in test mode, verify the results
    if (isTestMode) {
        verifyTestResults(workbook, outputSheetName);
    }
}

/**
 * Saved per-sheet notes from the previous report's "All Sheets" table.
 */
interface SheetNote {
    category: string | number | boolean;
    comment: string | number | boolean;
}

/**
 * Persistent Category / Comments. If a previous report exists, rename it to the backup name
 * (replacing any stale backup) and read its "All Sheets" table into a sheet name -> note map.
 * If only a backup exists - a previous run failed after parking it - the notes are read from
 * that instead, so they are never lost.
 *
 * The table is found by its header row: "Sheet" in A, "Category" in E, "Comments" in F.
 * A report without that header yields no notes.
 */
function parkPreviousReport(
    workbook: ExcelScript.Workbook,
    outputSheetName: string,
    backupSheetName: string
): Map<string, SheetNote> {
    const notes = new Map<string, SheetNote>();

    const current = workbook.getWorksheet(outputSheetName);
    let source = workbook.getWorksheet(backupSheetName);
    if (current) {
        if (source) {
            source.delete();          // stale backup from an earlier failed run
        }
        current.setName(backupSheetName);
        source = current;
    }
    if (!source) return notes;

    const used = source.getUsedRange(true);
    if (!used) return notes;
    const lastRow = used.getRowIndex() + used.getRowCount();
    const values = source.getRangeByIndexes(0, 0, lastRow, 6).getValues();

    let header = -1;
    for (let r = 0; r < values.length; r++) {
        if (String(values[r][0]) === "Sheet" &&
            String(values[r][4]) === "Category" &&
            String(values[r][5]) === "Comments") {
            header = r;
            break;
        }
    }
    if (header === -1) return notes;

    for (let r = header + 1; r < values.length && String(values[r][0]) !== ""; r++) {
        const name = String(values[r][0]).replace(/ \(hidden\)$/, "");
        const category = values[r][4];
        const comment = values[r][5];
        const blank = (v: string | number | boolean) => v === "" || v === null;
        if (!blank(category) || !blank(comment)) {
            notes.set(name, {
                category: blank(category) ? "" : category,
                comment: blank(comment) ? "" : comment
            });
        }
    }
    return notes;
}

/**
 * Convert column letter(s) to zero-based index
 */
function columnToIndex(column: string): number {
    let index = 0;
    for (let i = 0; i < column.length; i++) {
        index = index * 26 + (column.charCodeAt(i) - 64);
    }
    return index - 1;
}

/**
 * Convert zero-based index to column letter(s)
 */
function indexToColumn(index: number): string {
    let column = "";
    let temp = index + 1;
    while (temp > 0) {
        const remainder = (temp - 1) % 26;
        column = String.fromCharCode(65 + remainder) + column;
        temp = Math.floor((temp - 1) / 26);
    }
    return column;
}

/**
 * Detect if the workbook is empty (only default "Sheet1" with no data).
 * This triggers self-test mode.
 */
function detectTestMode(workbook: ExcelScript.Workbook): boolean {
    const sheets = workbook.getWorksheets();
    if (sheets.length !== 1) return false;
    if (sheets[0].getName() !== "Sheet1") return false;
    const usedRange = sheets[0].getUsedRange(true);
    if (usedRange) return false; // Sheet1 has data, not a blank workbook
    return true;
}

/**
 * Create test sheets and formulas for self-test mode.
 * Removes the default "Sheet1" and creates the test fixture.
 */
function setupTestWorkbook(workbook: ExcelScript.Workbook) {
    console.log("TEST MODE: Empty workbook detected. Creating test fixtures...");

    // Create test sheets in tab order
    // Tab order positions: Data=0, Q1 Sales=1, Bob's Report=2, It's Complex=3,
    //   Standalone=4, Hidden_Aux=5, Rock'n'Roll=6, Summary (Old)=7, Main=8
    const data = workbook.addWorksheet("Data");
    const q1Sales = workbook.addWorksheet("Q1 Sales");
    const bobsReport = workbook.addWorksheet("Bob's Report");
    const itsComplex = workbook.addWorksheet("It's Complex");
    const standalone = workbook.addWorksheet("Standalone");
    const hiddenAux = workbook.addWorksheet("Hidden_Aux");
    const rocknroll = workbook.addWorksheet("Rock'n'Roll");
    const summaryOld = workbook.addWorksheet("Summary (Old)");
    const main = workbook.addWorksheet("Main");

    // Delete the default Sheet1
    const sheet1 = workbook.getWorksheet("Sheet1");
    if (sheet1) sheet1.delete();

    // Hide the Hidden_Aux sheet
    hiddenAux.setVisibility(ExcelScript.SheetVisibility.hidden);

    // Set up source values
    data.getRange("A1").setValue(100);
    q1Sales.getRange("A1").setValue(200);
    bobsReport.getRange("A1").setValue(300);
    itsComplex.getRange("A1").setValue(400);
    standalone.getRange("A1").setValue(999);
    hiddenAux.getRange("A1").setValue(500);
    rocknroll.getRange("A1").setValue(600);
    summaryOld.getRange("A1").setValue(700);

    // Cross-ref from a non-Main sheet: Summary (Old) -> Bob's Report
    summaryOld.getRange("A2").setFormula("='Bob''s Report'!A1");

    // Formulas on Main sheet testing various edge cases
    main.getRange("A1").setFormula("=Data!A1");                              // unquoted simple name
    main.getRange("A2").setFormula("='Q1 Sales'!A1");                        // quoted (space)
    main.getRange("A3").setFormula("='Bob''s Report'!A1");                   // single apostrophe
    main.getRange("A4").setFormula("='It''s Complex'!A1");                   // single apostrophe
    main.getRange("A5").setFormula("=Data!A1+'Bob''s Report'!A1");           // two refs in one formula
    main.getRange("A6").setFormula("=Hidden_Aux!A1");                        // hidden sheet (unquoted)
    main.getRange("A7").setFormula("='Rock''n''Roll'!A1");                   // multiple apostrophes
    main.getRange("A8").setFormula("='Summary (Old)'!A1");                   // special chars (parens)
    main.getRange("A9").setFormula("=Main!A1");                              // self-reference (should be ignored)
    main.getRange("A10").setFormula("=Data!A1+'Q1 Sales'!A1+'It''s Complex'!A1"); // 3 refs in one formula

    // A fake previous report, to test that Category / Comments carry over and drive the order:
    //   Data                -> kept  (category "Inputs")
    //   Hidden_Aux (hidden) -> kept  (old-style name with suffix is matched to Hidden_Aux;
    //                                 category "inputs" in lower case still groups with "Inputs")
    //   Main                -> kept  (category only, no comment)
    //   Gone Sheet          -> skipped (no such sheet)
    const previous = workbook.addWorksheet("Sheet Map");
    previous.getRange("A1").setValue("All Sheets");
    previous.getRange("A2:F6").setValues([
        ["Sheet", "Precedents", "Dependents", "Hidden", "Category", "Comments"],
        ["Data", false, true, false, "Inputs", "Raw inputs"],
        ["Hidden_Aux (hidden)", false, true, true, "inputs", "Helper lookups"],
        ["Main", true, false, false, "Reports", ""],
        ["Gone Sheet", false, false, false, "Old", "Sheet was deleted"]
    ]);

    console.log("TEST MODE: Test fixtures created. Running analysis...");
}

/**
 * Verify the analysis output matches expected results.
 * Reads back the "Sheet Map" sheet and checks each value.
 */
function verifyTestResults(workbook: ExcelScript.Workbook, outputSheetName: string) {
    console.log("TEST MODE: Verifying results...");
    const output = workbook.getWorksheet(outputSheetName);
    if (!output) {
        console.log("FAIL: Output sheet not found.");
        return;
    }

    const failures: string[] = [];

    // Helper to check a cell value
    const expectCell = (cell: string, expected: string | number | boolean) => {
        const actual = output.getRange(cell).getValue();
        const actualStr = String(actual);
        const expectedStr = String(expected);
        if (actualStr !== expectedStr) {
            failures.push(`${cell}: expected "${expectedStr}", got "${actualStr}"`);
        }
    };

    // Helper to check a cell's hyperlink document reference.
    // Pass null to assert that the cell has NO hyperlink.
    const expectLink = (cell: string, expected: string | null) => {
        const link = output.getRange(cell).getHyperlink();
        const actual = link ? String(link.documentReference) : "";
        const expectedStr = expected === null ? "" : expected;
        if (actual !== expectedStr) {
            failures.push(`${cell} link: expected "${expectedStr}", got "${actual}"`);
        }
    };

    // Layout of the report for the test fixture:
    //   Row 1        "All Sheets"
    //   Row 2        Sheet | Precedents | Dependents | Hidden
    //   Rows 3-11    all 9 sheets in tab order
    //   Row 14       "Cross-Sheet References"   (row 11 + 2 blank rows + 1)
    //   Row 15       column headers
    //   Rows 16-23   8 relationship rows
    //   Row 26       "Sheets with No References"; 27 header; 28 Standalone
    //   Row 31       "Summary"; rows 32-40 summary data

    // --- All Sheets ---
    expectCell("A1", "All Sheets");
    expectCell("A2", "Sheet");
    expectCell("B2", "Precedents");
    expectCell("C2", "Dependents");
    expectCell("D2", "Hidden");
    expectCell("E2", "Category");
    expectCell("F2", "Comments");
    // Ordered by Category (A-Z, case-insensitive, uncategorised last), then tab order:
    //   inputs:  Data (tab 0), Hidden_Aux (tab 5)
    //   Reports: Main (tab 8)
    //   (none):  Q1 Sales, Bob's Report, It's Complex, Standalone, Rock'n'Roll, Summary (Old)
    // [row, sheet, precedents, dependents, hidden, category, comment]
    const allSheetsExpected: [number, string, boolean, boolean, boolean, string, string][] = [
        [3,  "Data",          false, true,  false, "Inputs",  "Raw inputs"],
        [4,  "Hidden_Aux",    false, true,  true,  "inputs",  "Helper lookups"],
        [5,  "Main",          true,  false, false, "Reports", ""],
        [6,  "Q1 Sales",      false, true,  false, "",        ""],
        [7,  "Bob's Report",  false, true,  false, "",        ""],
        [8,  "It's Complex",  false, true,  false, "",        ""],
        [9,  "Standalone",    false, false, false, "",        ""],
        [10, "Rock'n'Roll",   false, true,  false, "",        ""],
        [11, "Summary (Old)", true,  true,  false, "",        ""]
    ];
    for (const [r, name, prec, dep, hid, cat, comment] of allSheetsExpected) {
        expectCell(`A${r}`, name);
        expectCell(`B${r}`, prec);
        expectCell(`C${r}`, dep);
        expectCell(`D${r}`, hid);
        expectCell(`E${r}`, cat);
        expectCell(`F${r}`, comment);
    }
    expectLink("A3", "'Data'!A1");           // all-sheets list is linked
    expectLink("A4", null);                  // ...except hidden sheets

    // Notes for "Gone Sheet" must not appear anywhere
    for (let r = 3; r <= 11; r++) {
        if (String(output.getRange(`F${r}`).getValue()) === "Sheet was deleted" ||
            String(output.getRange(`E${r}`).getValue()) === "Old") {
            failures.push(`row ${r}: notes for a deleted sheet were carried over`);
        }
    }
    // The parked backup is removed once the new report is complete
    if (workbook.getWorksheet("Sheet Map (prev)")) {
        failures.push(`backup sheet "Sheet Map (prev)" was not deleted`);
    }

    // --- Cross-Sheet References ---
    expectCell("A14", "Cross-Sheet References");
    expectCell("A15", "Source Sheet");
    expectCell("B15", "Target Sheet");
    expectCell("C15", "External");
    expectCell("D15", "Reference Count");
    expectCell("E15", "Sample Cells (up to 5)");

    // 8 relationship rows (16-23), sorted by source tab order then target tab order.
    // Source tab order: Summary (Old)=7, Main=8, so Summary (Old) comes first.
    // [row, source, target, count, sample cells]
    const relExpected: [number, string, string, number, string][] = [
        [16, "Summary (Old)", "Bob's Report",        1, "A2"],          // apostrophe in target
        [17, "Main",          "Data",                3, "A1, A5, A10"], // unquoted name
        [18, "Main",          "Q1 Sales",            2, "A2, A10"],     // quoted (space)
        [19, "Main",          "Bob's Report",        2, "A3, A5"],      // apostrophe
        [20, "Main",          "It's Complex",        2, "A4, A10"],     // apostrophe
        [21, "Main",          "Hidden_Aux (hidden)", 1, "A6"],          // hidden sheet
        [22, "Main",          "Rock'n'Roll",         1, "A7"],          // multiple apostrophes
        [23, "Main",          "Summary (Old)",       1, "A8"]           // parens in name
    ];
    for (const [r, src, tgt, count, cells] of relExpected) {
        expectCell(`A${r}`, src);
        expectCell(`B${r}`, tgt);
        expectCell(`C${r}`, "");
        expectCell(`D${r}`, count);
        expectCell(`E${r}`, cells);
    }
    // Self-reference (Main!A9 = =Main!A1) must be ignored: row 24 is the first blank row.
    expectCell("A24", "");

    // Hyperlinks: Source Sheet aims at the FIRST referencing cell; Target Sheet at A1.
    expectLink("A16", "'Summary (Old)'!A2");  // source, parens in name, first cell A2
    expectLink("B16", "'Bob''s Report'!A1");  // target, apostrophe doubled
    expectLink("A17", "'Main'!A1");           // source, first of A1/A5/A10
    expectLink("B17", "'Data'!A1");           // target, simple name still quoted
    expectLink("B20", "'It''s Complex'!A1");  // target, apostrophe doubled
    expectLink("A21", "'Main'!A6");           // source, first cell is A6
    expectLink("B21", null);                  // target Hidden_Aux is hidden -> NOT linked
    expectLink("B22", "'Rock''n''Roll'!A1");  // target, two apostrophes doubled

    // --- Sheets with No References ---
    expectCell("A26", "Sheets with No References");
    expectCell("A27", "Sheet Name");
    expectCell("A28", "Standalone");
    expectLink("A28", "'Standalone'!A1");     // no-references list is linked too

    // --- Summary ---
    expectCell("A31", "Summary");
    expectCell("B32", 9);   // Total sheets
    expectCell("B33", 1);   // Hidden sheets (Hidden_Aux)
    expectCell("B34", 2);   // Sheets with outgoing internal refs (Main, Summary (Old))
    expectCell("B35", 7);   // Sheets being referenced internally
    expectCell("B36", 0);   // Sheets with external refs
    expectCell("B37", 1);   // Sheets with no references (Standalone)
    expectCell("B38", 8);   // Total internal relationships
    expectCell("B39", 0);   // External workbooks referenced
    expectCell("B40", 0);   // Total external relationships

    // Report results to console and to the output sheet
    const testStartRow = 43; // well below last summary row (40)
    const headerCell = output.getRange(`A${testStartRow}`);
    headerCell.setValue("Self-Test Results");
    headerCell.getFormat().getFont().setBold(true);
    headerCell.getFormat().getFont().setSize(14);

    if (failures.length === 0) {
        console.log("TEST MODE: ALL TESTS PASSED");
        const resultCell = output.getRange(`A${testStartRow + 1}`);
        resultCell.setValue("ALL TESTS PASSED");
        resultCell.getFormat().getFont().setColor("#107C10");
        resultCell.getFormat().getFont().setBold(true);
    } else {
        console.log(`TEST MODE: ${failures.length} TEST(S) FAILED:`);
        const resultCell = output.getRange(`A${testStartRow + 1}`);
        resultCell.setValue(`${failures.length} TEST(S) FAILED:`);
        resultCell.getFormat().getFont().setColor("#D13438");
        resultCell.getFormat().getFont().setBold(true);

        for (let i = 0; i < failures.length; i++) {
            console.log(`  FAIL: ${failures[i]}`);
            output.getRange(`A${testStartRow + 2 + i}`).setValue(`FAIL: ${failures[i]}`);
            output.getRange(`A${testStartRow + 2 + i}`).getFormat().getFont().setColor("#D13438");
        }
    }

    output.getRange("A:F").getFormat().autofitColumns();
}

// SELF-TEST: Open a blank workbook (just "Sheet1", no data) and run this script.
// It will create test fixtures, run the analysis, and verify results automatically.
