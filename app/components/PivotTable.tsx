'use client'
import { useMemo } from "react"
import { useReactTable, getCoreRowModel, createColumnHelper, flexRender } from "@tanstack/react-table"
import { PivotResult } from "../lib/pivot"

const columnHelper = createColumnHelper<Record<string, unknown>>()

interface PivotTableProps {
    title: string
    pivot: PivotResult
    rowField?: string
}

function PivotTable(props: PivotTableProps) {
    const { title, pivot, rowField = 'Event Type' }= props
    const { pivotRows, columns, columnTotals, grandTotal } = pivot

    const pivotColumns = useMemo(() => [
        columnHelper.accessor(rowField, { header: rowField }),
        ...columns.map((col) => columnHelper.accessor(col, { header: col })),
        columnHelper.accessor('Total', { header: 'Total' })
    ], [columns, rowField])

    const table = useReactTable({
        data: pivotRows,
        columns: pivotColumns,
        getCoreRowModel: getCoreRowModel(),
    })

    return (
        <div className="mt-6 max-w-fit border-2 border-black text-black bg-white">
            <div className="bg-green-100 border-b-2 border-black px-3 py-1 font-semibold text-center">
                {title}
            </div>
            <table className="border-collapse">
                <thead>
                    {table.getHeaderGroups().map((headerGroup) => (
                        <tr key={headerGroup.id}>
                            {headerGroup.headers.map((header) => (
                                <th
                                    key={header.id}
                                    className="bg-amber-400 border border-black px-3 py-1 text-sm font-semibold"
                                >
                                    {flexRender(header.column.columnDef.header, header.getContext())}
                                </th>
                            ))}
                        </tr>
                    ))}
                </thead>
                <tbody>
                    {table.getRowModel().rows.map((row) => (
                        <tr key={row.id}>
                            {row.getVisibleCells().map((cell) => (
                                <td
                                    key={cell.id}
                                    className={`border border-black px-3 py-1 text-sm ${
                                        cell.column.id === rowField ? 'text-left' : 'text-center'
                                    } ${cell.column.id === 'Total' ? 'font-semibold bg-blue-50' : ''}`}
                                >
                                    {flexRender(cell.column.columnDef.cell, cell.getContext())}
                                </td>
                            ))}
                        </tr>
                    ))}

                </tbody>
                <tfoot>
                    <tr className="bg-blue-50 font-semibold">
                        <td className="border border-black px-3 py-1 text-sm text-center">Total</td>
                        {columns.map((col) => (
                            <td key={col} className="border border-black px-3 py-1 text-sm text-center">
                                {columnTotals[col]}
                            </td>
                        ))}
                        <td className="border border-black px-3 py-1 text-sm text-center">{grandTotal}</td>
                    </tr>
                </tfoot>
            </table>
        </div>
    )
}

export default PivotTable
