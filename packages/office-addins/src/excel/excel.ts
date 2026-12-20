import { isRefusal, refuse, type Refusal } from '@office/core'
import { excelSources, type Storage, type Sources } from './bindings.ts'
import type { Selection } from '../model/selection.ts'
import { readRange, type SelectedRange } from './range.ts'

export interface Request {
  readonly workbook: Storage & { readonly getSelectedRange: () => SelectedRange }
  readonly sync: () => Promise<unknown>
}
export interface ExcelRuntime { readonly run: <T>(perform: (context: Request) => Promise<T>) => Promise<T> }
export interface OfficeRuntime {
  readonly onReady: () => Promise<{ readonly host: string | null; readonly platform: string | null }>
  readonly context: {
    readonly requirements: { readonly isSetSupported: (name: string, version: string) => boolean }
    readonly document: { readonly mode: string }
  }
}
interface Chart { readonly name: string; readonly chartType: 'ColumnClustered' }
export interface ExcelPane extends Sources {
  readonly platform: string
  readonly writable: boolean
  readonly read: () => Promise<Selection | Refusal>
  readonly insert: (preview: Selection) => Promise<Chart | Refusal>
}

export async function openExcel(office?: OfficeRuntime, excel?: ExcelRuntime): Promise<ExcelPane | Refusal> {
  const unavailable = refuse('unsupported', 'Open this pane in Excel with ExcelApi 1.2 or later.')
  if (!office || !excel || typeof excel.run !== 'function') return unavailable
  try {
    const { host, platform } = await office.onReady()
    if (host !== 'Excel' || !office.context.requirements.isSetSupported('ExcelApi', '1.2')) return unavailable
    const writable = () => office.context.document.mode === 'readWrite'
    let current: Selection | undefined
    let revision = 0
    const visit = async <T>(perform: (selection: Selection, range: SelectedRange, context: Request) => Promise<T | Refusal>): Promise<T | Refusal> => {
      return excel.run(async (context) => {
        if (typeof context.workbook.getSelectedRange !== 'function') return unavailable
        const range = context.workbook.getSelectedRange()
        const selection = await readRange(range, () => context.sync())
        return isRefusal(selection) ? selection : perform(selection, range, context)
      })
    }
    return {
      ...excelSources(excel, office.context.requirements.isSetSupported('ExcelApi', '1.4'), writable, (preview) => current !== undefined && preview === current),
      platform: platform ?? 'Unknown platform', get writable() { return writable() },
      async read() {
        const request = ++revision
        current = undefined
        try {
          const result = await visit<Selection>(async (selection) => selection)
          if (revision !== request) return refuse('changed_since', 'A newer selection was requested.')
          if (!isRefusal(result)) current = result
          return result
        } catch {
          return refuse('invalid', 'Excel could not read the selection. Select one rectangle and try again.')
        }
      },
      async insert(preview) {
        const request = revision
        const stale = refuse('changed_since', 'The preview has changed. Read the selection again.')
        if (!current || preview !== current) return stale
        current = undefined
        const denied = refuse('not_allowed', 'This workbook is read-only.')
        const uncertain = refuse('locked', 'Check the worksheet for a new chart before trying again.')
        try {
          if (!writable()) return denied
          return await visit<Chart>(async (selection, range, context) => {
            if (request !== revision || JSON.stringify(selection) !== JSON.stringify(preview)) return stale
            if (!selection.rows.some((row) => row.some((cell) => cell.kind === 'number'))) return refuse('invalid', 'Include a number to chart.')
            const charts = range.worksheet.charts
            if (typeof charts?.add !== 'function') return refuse('unsupported', 'This Excel build cannot create a chart.')
            if (!writable()) return denied
            const chart = charts.add('ColumnClustered', range, 'Auto')
            chart.load('name,chartType')
            await context.sync()
            if (typeof chart.name !== 'string' || !chart.name || chart.chartType !== 'ColumnClustered') return uncertain
            return { name: chart.name, chartType: chart.chartType }
          })
        } catch {
          return uncertain
        }
      },
    }
  } catch {
    return unavailable
  }
}
