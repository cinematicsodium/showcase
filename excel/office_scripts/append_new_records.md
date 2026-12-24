# APPEND NEW RECORDS

- Check that both tables and all mapped columns exist.
- Reject invalid or duplicate record IDs within each table.
- Skip source records whose IDs already exist in the target table.
- Map source values to target columns and append the new rows.
- Copy formulas from the first target row into unmapped columns in the new rows.
- Log the number of source, added, and skipped records.

```typescript
type CellValue = string | number | boolean;
type ColumnMapping = [string, string];

const SOURCE_TABLE: string = "qry.sample_source";
const TARGET_TABLE: string = "tbl.sample_report";

const MAPPINGS: ColumnMapping[] = [
    ["RECORD_ID", "RecordID"],
    ["PERSON_ID", "PersonID"],
    ["PERSON_NAME", "PersonName"],
    ["EVENT_DATE", "EventDate"],
    ["EVENT_DESCRIPTION", "EventDescription"],
    ["EVENT_CODE", "EventCode"],
    ["GROUP_CODE", "GroupCode"]
];

function main(workbook: ExcelScript.Workbook): void {
    const source: ExcelScript.Table = getTable(
        workbook, SOURCE_TABLE
    );

    const target: ExcelScript.Table = getTable(
        workbook, TARGET_TABLE
    );

    const sourceIndexes: number[] = getColumnIndexes(
        source,
        MAPPINGS.map((mapping: ColumnMapping): string => mapping[0])
    );

    const targetIndexes: number[] = getColumnIndexes(
        target,
        MAPPINGS.map((mapping: ColumnMapping): string => mapping[1])
    );

    const sourceRows: CellValue[][] = getRows(source);
    const targetCount: number = target.getRowCount();

    const targetIDs: Set<string> = getTargetIDs(target);

    const newRows: CellValue[][] = buildNewRows(
        sourceRows,
        sourceIndexes,
        targetIndexes,
        targetIDs,
        target.getColumns().length
    );

    if (newRows.length > 0) {
        if (targetCount === 0) {
            throw new Error(
                `Cannot append to ${TARGET_TABLE}: ` +
                "the table has no existing formula template row."
            );
        }

        const formulas: Map<number, string> = getFormulaTemplate(
            target,
            targetIndexes
        );

        target.addRows(-1, newRows);

        extendFormulas(
            target,
            formulas,
            targetCount,
            newRows.length
        );
    }

    console.log(JSON.stringify({
        source: sourceRows.length,
        added: newRows.length,
        skipped: sourceRows.length - newRows.length
    }));
}

function getTable(
    workbook: ExcelScript.Workbook,
    name: string
): ExcelScript.Table {
    const table: ExcelScript.Table = workbook.getTable(name);

    if (!table) {
        throw new Error(`Missing table: ${name}`);
    }

    return table;
}

function getColumnIndexes(
    table: ExcelScript.Table,
    names: string[]
): number[] {
    const headers: string[] = table
        .getHeaderRowRange()
        .getTexts()[0];

    const tableName: string = table.getName();

    return names.map((name: string): number => {
        const index: number = headers.indexOf(name);

        if (index === -1) {
            throw new Error(
                `Missing column: ${tableName}[${name}]`
            );
        }

        return index;
    });
}

function getRows(
    table: ExcelScript.Table
): CellValue[][] {
    if (table.getRowCount() === 0) {
        return [];
    }

    return table
        .getRangeBetweenHeaderAndTotal()
        .getValues();
}

function getTargetIDs(
    target: ExcelScript.Table
): Set<string> {
    const ids: Set<string> = new Set<string>();

    if (target.getRowCount() === 0) {
        return ids;
    }

    const rows: CellValue[][] = target
        .getColumnByName("RecordID")
        .getRangeBetweenHeaderAndTotal()
        .getValues();

    for (const row of rows) {
        const id: CellValue = row[0];

        if (typeof id === "string" && !id.trim()) {
            continue;
        }

        if (typeof id !== "string") {
            throw new Error(
                `Invalid target ID: ${id}`
            );
        }

        if (ids.has(id)) {
            throw new Error(
                `Duplicate target ID: ${id}`
            );
        }

        ids.add(id);
    }

    return ids;
}

function buildNewRows(
    sourceRows: CellValue[][],
    sourceIndexes: number[],
    targetIndexes: number[],
    targetIDs: Set<string>,
    targetWidth: number
): CellValue[][] {
    const seen: Set<string> = new Set<string>();
    const newRows: CellValue[][] = [];

    for (const sourceRow of sourceRows) {
        const id: CellValue = sourceRow[sourceIndexes[0]];

        if (typeof id !== "string" || !id.trim()) {
            throw new Error(
                "Invalid or blank source ID"
            );
        }

        if (seen.has(id)) {
            throw new Error(
                `Duplicate source ID: ${id}`
            );
        }

        seen.add(id);

        if (targetIDs.has(id)) {
            continue;
        }

        const row: CellValue[] = Array(targetWidth).fill("");

        for (
            let index: number = 0;
            index < sourceIndexes.length;
            index++
        ) {
            row[targetIndexes[index]] =
                sourceRow[sourceIndexes[index]];
        }

        newRows.push(row);
    }

    return newRows;
}

function getFormulaTemplate(
    target: ExcelScript.Table,
    mappedIndexes: number[]
): Map<number, string> {
    const formulas: string[] = target
        .getRangeBetweenHeaderAndTotal()
        .getRow(0)
        .getFormulasR1C1()[0];

    const template: Map<number, string> =
        new Map<number, string>();

    for (
        let index: number = 0;
        index < formulas.length;
        index++
    ) {
        if (mappedIndexes.includes(index)) {
            continue;
        }

        const formula: string = formulas[index];

        if (
            typeof formula === "string" &&
            formula.startsWith("=")
        ) {
            template.set(index, formula);
        }
    }

    return template;
}

function extendFormulas(
    target: ExcelScript.Table,
    template: Map<number, string>,
    startRow: number,
    rowCount: number
): void {
    if (rowCount <= 0 || template.size === 0) {
        return;
    }

    const body: ExcelScript.Range =
        target.getRangeBetweenHeaderAndTotal();

    template.forEach((
        formula: string,
        index: number
    ): void => {
        const formulaRange: ExcelScript.Range = body
            .getCell(startRow, index)
            .getResizedRange(rowCount - 1, 0);

        const formulaRows: string[][] = Array.from(
            { length: rowCount },
            (): string[] => [formula]
        );

        formulaRange.setFormulasR1C1(formulaRows);
    });
}
```
