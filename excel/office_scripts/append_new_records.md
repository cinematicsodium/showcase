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
    const source: ExcelScript.Table = get_table(
        workbook, SOURCE_TABLE
    );

    const target: ExcelScript.Table = get_table(
        workbook, TARGET_TABLE
    );

    const source_indexes: number[] = get_column_indexes(
        source,
        MAPPINGS.map((mapping: ColumnMapping): string => mapping[0])
    );

    const target_indexes: number[] = get_column_indexes(
        target,
        MAPPINGS.map((mapping: ColumnMapping): string => mapping[1])
    );

    const source_rows: CellValue[][] = get_rows(source);
    const target_count: number = target.getRowCount();

    const target_ids: Set<string> = get_target_ids(target);

    const new_rows: CellValue[][] = build_new_rows(
        source_rows,
        source_indexes,
        target_indexes,
        target_ids,
        target.getColumns().length
    );

    if (new_rows.length > 0) {
        if (target_count === 0) {
            throw new Error(
                `Cannot append to ${TARGET_TABLE}: ` +
                "the table has no existing formula template row."
            );
        }

        const formulas: Map<number, string> = get_formula_template(
            target,
            target_indexes
        );

        target.addRows(-1, new_rows);

        extend_formulas(
            target,
            formulas,
            target_count,
            new_rows.length
        );
    }

    console.log(JSON.stringify({
        source: source_rows.length,
        added: new_rows.length,
        skipped: source_rows.length - new_rows.length
    }));
}

function get_table(
    workbook: ExcelScript.Workbook,
    name: string
): ExcelScript.Table {
    const table: ExcelScript.Table = workbook.get_table(name);

    if (!table) {
        throw new Error(`Missing table: ${name}`);
    }

    return table;
}

function get_column_indexes(
    table: ExcelScript.Table,
    names: string[]
): number[] {
    const headers: string[] = table
        .getHeaderRowRange()
        .getTexts()[0];

    const table_name: string = table.getName();

    return names.map((name: string): number => {
        const index: number = headers.indexOf(name);

        if (index === -1) {
            throw new Error(
                `Missing column: ${table_name}[${name}]`
            );
        }

        return index;
    });
}

function get_rows(
    table: ExcelScript.Table
): CellValue[][] {
    if (table.getRowCount() === 0) {
        return [];
    }

    return table
        .getRangeBetweenHeaderAndTotal()
        .getValues();
}

function get_target_ids(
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

function build_new_rows(
    source_rows: CellValue[][],
    source_indexes: number[],
    target_indexes: number[],
    target_ids: Set<string>,
    target_width: number
): CellValue[][] {
    const seen: Set<string> = new Set<string>();
    const new_rows: CellValue[][] = [];

    for (const source_row of source_rows) {
        const id: CellValue = source_row[source_indexes[0]];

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

        if (target_ids.has(id)) {
            continue;
        }

        const row: CellValue[] = Array(target_width).fill("");

        for (
            let index: number = 0;
            index < source_indexes.length;
            index++
        ) {
            row[target_indexes[index]] =
                source_row[source_indexes[index]];
        }

        new_rows.push(row);
    }

    return new_rows;
}

function get_formula_template(
    target: ExcelScript.Table,
    mapped_indexes: number[]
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
        if (mapped_indexes.includes(index)) {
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

function extend_formulas(
    target: ExcelScript.Table,
    template: Map<number, string>,
    start_row: number,
    row_count: number
): void {
    if (row_count <= 0 || template.size === 0) {
        return;
    }

    const body: ExcelScript.Range =
        target.getRangeBetweenHeaderAndTotal();

    template.forEach((
        formula: string,
        index: number
    ): void => {
        const formula_range: ExcelScript.Range = body
            .getCell(start_row, index)
            .getResizedRange(row_count - 1, 0);

        const formula_rows: string[][] = Array.from(
            { length: row_count },
            (): string[] => [formula]
        );

        formula_range.setFormulasR1C1(formula_rows);
    });
}
```
