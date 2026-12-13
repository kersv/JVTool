'use client';
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'
import { useState, useMemo } from 'react'
import PivotTable from './PivotTable';
import { buildPivot, PivotResult } from '../lib/pivot';


const ALL_BORDERS: Partial<ExcelJS.Borders> = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' },
}

const defaultFilter = ["Professional", "Total Amount Disputed", "Date", "File #" ,"Area of Law", "Case Name", "Index #", "Event Type", "Details", "Status", "County", "Acct#", "NFS/A #", "Adverse Attorney", "Event Date (DOA)", "Is Completed", "Completed Date", "Issue# 1-10"]
const DEFAULT_NOT_NTA_DISCOVERY_PROFESSIONAL = ["CNU", "LSC"]
const DEFAULT_MOTIONS_PROFESSIONAL = ["EF", "TP", "HCW", "NG", "Atty"]
const notNtaDiscoveryEventTypes = ["Discovery Prep", "Reminder - Notice To Admit", "Notice of Trial - Receipt from Plaintiff"]
const motionsEventTypes = ["AIO/Reply", "Order to Show Cause", "Reminder - Cross Motion due", "Reminder - Motion due"]


// Fallback professional when none of the allowed names match (e.g. a typo). TODO: move to a settings page.
const eventTypeFallbackProfessional: Record<string, string> = {
    "Discovery Prep": "LSC",
    "Notice of Trial - Receipt from Plaintiff": "CNU",
    "Reminder - Notice To Admit": "LSC",
    "AIO/Reply": "EF",
    "Order to Show Cause": "EF",
    "Reminder - Cross Motion due": "EF",
    "Reminder - Motion due": "EF",
}

const allEventTypes = [...notNtaDiscoveryEventTypes, ...motionsEventTypes]
const normalize = (value: unknown) => String(value ?? '').trim().toLowerCase()
// Lowercased event type -> canonical spelling, so differently cased exports still match the lists above.
const eventTypeLookup = Object.fromEntries(allEventTypes.map((type) => [normalize(type), type]))

function PivotTool() {
    const [jsonData, setJsonData] = useState<Record<string, unknown>[]>([])

    const colCleaned = useMemo(() => {
        return jsonData.map((row) => Object.fromEntries(defaultFilter.map((col) => {
            const value = typeof row[col] === 'string' ? row[col].trim() : row[col]
            return [col, col === 'Event Type' ? eventTypeLookup[normalize(value)] ?? value : value]
        })))
    }, [jsonData])

    const allMotion = useMemo(() => {
        const notCompleted = colCleaned.filter((row) => normalize(row['Is Completed']) !== 'yes')
        const status = notCompleted.filter((row) => normalize(row['Status']) !== 'closed')
        return status.filter((row) => allEventTypes.includes(row['Event Type'] as string))
    }, [colCleaned])

    const deduped = useMemo(() => {
        const seen = new Set<string>()
        const result = allMotion.filter((row) => {
            const key = `${row['File #']}-${row['Event Type']}-${row['Event Date (DOA)']}`
            if (seen.has(key)) {
                return false
            }
            seen.add(key)
            return true
        })
        console.log(`Deduplicated ${allMotion.length - result.length} rows`)
        return result
    },[allMotion])

    // Rybak cases dated 2024 or earlier are dropped from the report. Rows without a real Date are kept.
    const isRemovedRybakCase = (row: Record<string, unknown>) => {
        const attorney = String(row['Adverse Attorney']).toLowerCase().includes('rybak')
        const year = row['Date'] instanceof Date ? row['Date'].getFullYear() : null
        return attorney && year !== null && year < 2025
    }

    const removedRybak = useMemo(() => {
        return deduped.filter(isRemovedRybakCase)
    }, [deduped])

    const dedupedNoRybak = useMemo(() => {
        return deduped.filter((row) => !isRemovedRybakCase(row))
    }, [deduped])

    const removedDuplicates = useMemo(() => {
        const dedupedSet = new Set(deduped)
        return allMotion.filter((row) => !dedupedSet.has(row))
    }, [allMotion, deduped])



    const professionalCleaned = useMemo(() => {
        return dedupedNoRybak.map((row) => {
            const event = row['Event Type']
            const allowed = notNtaDiscoveryEventTypes.includes(event as string)
                ? DEFAULT_NOT_NTA_DISCOVERY_PROFESSIONAL
                : motionsEventTypes.includes(event as string)
                ? DEFAULT_MOTIONS_PROFESSIONAL
                : null

            if (!allowed) return row

            const filteredNames = String(row['Professional'])
                .split(';')
                .map((name) => allowed.find((a) => normalize(a) === normalize(name)))
                .filter((name): name is string => !!name)

            const names = filteredNames.length > 0
                ? filteredNames
                : [eventTypeFallbackProfessional[event as string]]

            return { ...row, Professional: names.join('; ') }
        })
    }, [dedupedNoRybak])

    const handleFileChange = async (e : React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0]
        if (!file) return

        const data = await file?.arrayBuffer()
        const workbook = XLSX.read(data, { type: 'array', cellDates: true })
        const sheet = workbook.Sheets[workbook.SheetNames[0]]
        const parsedData =XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: ""})
        setJsonData(parsedData)

    }

    const not_nta_discovery = useMemo(() => {
        return professionalCleaned.filter((row) => row['Event Type'] === "Discovery Prep" || row['Event Type'] === "Reminder - Notice To Admit" || row['Event Type'] === "Notice of Trial - Receipt from Plaintiff")
    },[professionalCleaned])

    const motions = useMemo(() => {
        return professionalCleaned.filter((row) => row['Event Type'] === "AIO/Reply" || row['Event Type'] === "Order to Show Cause" || row['Event Type'] === "Reminder - Cross Motion due" || row['Event Type'] === "Reminder - Motion due")
    },[professionalCleaned])

    const currentDate = new Date().setHours(0, 0, 0, 0)
    const pendingTask = useMemo(() => {

        return professionalCleaned.filter((row) => {
            const taskDate = row['Date']
            return taskDate instanceof Date && taskDate.getTime() >= currentDate
        })
    }, [professionalCleaned, currentDate])


    const expiredTask = useMemo(() => {

        return professionalCleaned.filter((row) => {
            const taskDate = row['Date']
            return taskDate instanceof Date && taskDate.getTime() < currentDate
        })
    }, [professionalCleaned, currentDate])

    const pendingMotions = useMemo(() => {
        return pendingTask.filter((row) => {
            return motionsEventTypes.includes(row['Event Type'] as string)
        })
    }, [pendingTask])

    const pendingNotNtaDiscovery = useMemo(() => {
        return pendingTask.filter((row) => {
            return notNtaDiscoveryEventTypes.includes(row['Event Type'] as string)
        })
    }, [pendingTask])

    const expiredMotions = useMemo(() => {
        return expiredTask.filter((row) => {
            return motionsEventTypes.includes(row['Event Type'] as string)
        })
    }, [expiredTask])

    const expiredNotNtaDiscovery = useMemo(() => {
        return expiredTask.filter((row) => {
            return notNtaDiscoveryEventTypes.includes(row['Event Type'] as string)
        })
    }, [expiredTask])

    const addDataSheet = (workbook: ExcelJS.Workbook, name: string, data: Record<string, unknown>[]) => {
        const worksheet = workbook.addWorksheet(name)
        worksheet.properties.defaultRowHeight = 10
        worksheet.columns = defaultFilter.map((col) => ({ header: col, key: col, width: 15 }))
        data.forEach((row) => {
            worksheet.addRow(row).height = 15
        })

        const amountColumn = worksheet.getColumn('Total Amount Disputed')
        amountColumn.numFmt = '"$"#,##0.00'

        return worksheet
    }

    // Writes one pivot table at (startRow, startCol) and returns the row its totals landed on.
    const addPivotSheet = (worksheet: ExcelJS.Worksheet, title: string, rowField: string, pivot: PivotResult, startRow = 1, startCol = 1) => {
        const headers = [rowField, ...pivot.columns, 'Total']

        const styleCell = (cell: ExcelJS.Cell, value: unknown, argb: string | null, bold: boolean, horizontal: 'left' | 'center') => {
            cell.value = value as ExcelJS.CellValue
            if (argb) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } }
            cell.font = { bold }
            cell.alignment = { horizontal }
            cell.border = ALL_BORDERS
        }

        worksheet.mergeCells(startRow, startCol, startRow, startCol + headers.length - 1)
        styleCell(worksheet.getCell(startRow, startCol), title, 'FFD9EAD3', true, 'center')

        const headerRowNumber = startRow + 1
        headers.forEach((header, i) => {
            styleCell(worksheet.getCell(headerRowNumber, startCol + i), header, 'FFFFC000', true, 'center')
        })

        pivot.pivotRows.forEach((row, r) => {
            headers.forEach((header, i) => {
                styleCell(worksheet.getCell(headerRowNumber + 1 + r, startCol + i), row[header], null, false, i === 0 ? 'left' : 'center')
            })
        })

        const totalsRowNumber = headerRowNumber + 1 + pivot.pivotRows.length
        headers.forEach((header, i) => {
            const value = header === rowField ? 'Total' : header === 'Total' ? pivot.grandTotal : pivot.columnTotals[header]
            styleCell(worksheet.getCell(totalsRowNumber, startCol + i), value, 'FFDDEBF7', true, 'center')
        })

        const rowLabelMaxLen = Math.max(
            rowField.length,
            ...pivot.pivotRows.map((row) => String(row[rowField] ?? '').length)
        )
        const firstCol = worksheet.getColumn(startCol)
        firstCol.width = Math.max(firstCol.width ?? 0, rowLabelMaxLen + 2)

        headers.slice(1).forEach((_, i) => {
            const col = worksheet.getColumn(startCol + i + 1)
            col.width = Math.max(col.width ?? 0, 15)
        })
        return totalsRowNumber
    }

    const pendingMotionsByYearPivot = useMemo(() => {
        return buildPivot(pendingMotions, 'Event Type', (row) => {
            const dateValue = row['Date']
            return [dateValue instanceof Date ? String(dateValue.getFullYear()) : 'Unknown']
        })
    },[pendingMotions])

    const expiredMotionsByYearPivot = useMemo(() => {
        return buildPivot(expiredMotions, 'Event Type', (row) => {
            const dateValue = row['Date']
            return [dateValue instanceof Date ? String(dateValue.getFullYear()) : 'Unknown']
        })
    },[expiredMotions])

    const pendingNotNtaDiscoveryByYearPivot = useMemo(() => {
        return buildPivot(pendingNotNtaDiscovery, 'Event Type', (row) => {
            const dateValue = row['Date']
            return [dateValue instanceof Date ? String(dateValue.getFullYear()) : 'Unknown']
        })
    },[pendingNotNtaDiscovery])

    const expiredNotNtaDiscoveryByYearPivot = useMemo(() => {
        return buildPivot(expiredNotNtaDiscovery, 'Event Type', (row) => {
            const dateValue = row['Date']
            return [dateValue instanceof Date ? String(dateValue.getFullYear()) : 'Unknown']
        })
    },[expiredNotNtaDiscovery])

    const pendingMotionsByProfessionalPivot = useMemo(() => {
        return buildPivot(pendingMotions, 'Event Type', (row) => [String(row['Professional'])])
    },[pendingMotions])

    const expiredMotionsByProfessionalPivot = useMemo(() => {
        return buildPivot(expiredMotions, 'Event Type', (row) => [String(row['Professional'])])
    },[expiredMotions])

    const pendingNotNtaDiscoveryByProfessionalPivot = useMemo(() => {
        return buildPivot(pendingNotNtaDiscovery, 'Event Type', (row) => [String(row['Professional'])])
    },[pendingNotNtaDiscovery])

    const expiredNotNtaDiscoveryByProfessionalPivot = useMemo(() => {
        return buildPivot(expiredNotNtaDiscovery, 'Event Type', (row) => [String(row['Professional'])])
    },[expiredNotNtaDiscovery])

    const pendingTaskByProfessionalPivot = useMemo(() => {
        return buildPivot(pendingTask, 'Event Type', (row) => [String(row['Professional'])])
    },[pendingTask])

    const expiredTaskByProfessionalPivot = useMemo(() => {
        return buildPivot(expiredTask, 'Event Type', (row) => [String(row['Professional'])])
    },[expiredTask])


    const summaryTables = [
        { title: 'Pending Tasks Breakdown by Event Type and Professional', pivot: pendingTaskByProfessionalPivot },
        { title: 'Expired Tasks Breakdown by Event Type and Professional', pivot: expiredTaskByProfessionalPivot },
        { title: 'Pending Proactive Motions Breakdown by Year and Event Type', pivot: pendingMotionsByYearPivot },
        { title: 'Expired Proactive Motions Breakdown by Year and Event Type', pivot: expiredMotionsByYearPivot },
        { title: 'Pending Proactive Motions Breakdown by Event Type and Professional', pivot: pendingMotionsByProfessionalPivot },
        { title: 'Expired Proactive Motions Breakdown by Event Type and Professional', pivot: expiredMotionsByProfessionalPivot },
        { title: 'Pending NOT, NTA & Discovery Breakdown by Year', pivot: pendingNotNtaDiscoveryByYearPivot },
        { title: 'Expired NOT, NTA & Discovery Breakdown by Year', pivot: expiredNotNtaDiscoveryByYearPivot },
        { title: 'Pending NOT, NTA & Discovery Breakdown by Event Type and Professional', pivot: pendingNotNtaDiscoveryByProfessionalPivot },
        { title: 'Expired NOT, NTA & Discovery Breakdown by Event Type and Professional', pivot: expiredNotNtaDiscoveryByProfessionalPivot },
    ]

    const handleExport = async () => {
        const workbook = new ExcelJS.Workbook()
        const summary = workbook.addWorksheet('Summary')

        addDataSheet(workbook, 'All Data', professionalCleaned)
        addDataSheet(workbook, 'Motions', motions)
        addDataSheet(workbook, 'NOT.NAT & DISCOVERY', not_nta_discovery)
        addDataSheet(workbook, 'Removed Duplicates', removedDuplicates)
        addDataSheet(workbook, 'Rybak Cases Assign before 2025', removedRybak)

        // Two columns of tables: even indexes on the left, odd on the right, one blank column between.
        const leftWidth = Math.max(...summaryTables.filter((_, i) => i % 2 === 0).map((t) => t.pivot.columns.length + 2))
        const rightStartCol = leftWidth + 2
        let nextRow = 1
        for (let i = 0; i < summaryTables.length; i += 2) {
            const left = summaryTables[i]
            const right = summaryTables[i + 1]
            const leftEnd = addPivotSheet(summary, left.title, 'Event Type', left.pivot, nextRow, 1)
            const rightEnd = right ? addPivotSheet(summary, right.title, 'Event Type', right.pivot, nextRow, rightStartCol) : leftEnd
            nextRow = Math.max(leftEnd, rightEnd) + 2
        }

        const buffer = await workbook.xlsx.writeBuffer()
        const blob = new Blob([buffer], { type: 'application/octet-stream' })
        const url = URL.createObjectURL(blob)
        const a = document.createElement('a')
        a.href = url
        a.download = 'report.xlsx'
        a.click()
        URL.revokeObjectURL(url)
    }

  return (
    <>
        <input type='file' onChange={handleFileChange}/>
        <input type="button" onClick={handleExport} value="Export to Excel" disabled={jsonData.length === 0}/>
        {jsonData.length !== 0 ?
        <div className="grid grid-cols-2 gap-x-6 items-start">
            {summaryTables.map((table) => (
                <PivotTable key={table.title} title={table.title} pivot={table.pivot} />
            ))}
        </div>
        : null
        }
    </>
  )
}

export default PivotTool
