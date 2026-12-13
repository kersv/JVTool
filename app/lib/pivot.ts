export interface PivotResult {
    pivotRows: Record<string, unknown>[]
    columns: string[]
    columnTotals: Record<string, number>
    grandTotal: number
}

// Aggregates `data` into a cross table: one row per distinct row-key, one column per
// distinct column-key, cell = count of how many times that pair occurred.
export function buildPivot(
    data: Record<string, unknown>[],
    rowField: string,
    getColumnKeys: (row: Record<string, unknown>) => string[]
): PivotResult {
    const counts: Record<string, Record<string, number>> = {}
    const columnSet = new Set<string>()

    data.forEach((row) => {
        const rowKey = String(row[rowField] ?? '')
        const columnKeys = getColumnKeys(row)

        if (!counts[rowKey]) counts[rowKey] = {}

        columnKeys.forEach((columnKey) => {
            columnSet.add(columnKey)
            counts[rowKey][columnKey] = (counts[rowKey][columnKey] ?? 0) + 1
        })
    })

    const columns = Array.from(columnSet).sort()
    const columnTotals: Record<string, number> = Object.fromEntries(columns.map((col) => [col, 0]))
    let grandTotal = 0

    const pivotRows = Object.entries(counts).map(([rowKey, colCounts]) => {
        const row: Record<string, unknown> = { [rowField]: rowKey }
        let rowTotal = 0
        columns.forEach((col) => {
            const value = colCounts[col] ?? 0
            row[col] = value === 0 ? '' : value
            rowTotal += value
            columnTotals[col] += value
        })
        row['Total'] = rowTotal
        grandTotal += rowTotal
        return row
    })

    return { pivotRows, columns, columnTotals, grandTotal }
}
