import { approvalLog, type AgentControls } from '../model/activity.ts'
import { namedRange, type WorkbookNames } from './named.ts'
import { standalone } from '../model/standalone.ts'
import { previewWindow } from '../model/preview-window.ts'
import { pareto } from '../model/pareto.ts'
import { reporting, type Reporting } from './group.ts'
import { ownership, type Ownership } from './ownership.ts'
import { reconciliation, type Reconciliation } from './reconcile.ts'
import { Result, Schema } from 'effect'
import { editLease, type EditLease } from '../model/edit-lease.ts'
import type { HostProvider } from '../model/read-lease.ts'
import { source, target, definition, identity, type Definition, type Source } from '../model/source.ts'
import { managed, type Projections } from './projections.ts'
import { checkNative, registered, nativeType, type NativeType } from '../model/native-chart.ts'
import { excelApproval, type ExcelApproval } from './approval.ts'
import type { OfficeRuntime } from '../model/office.ts'
import { oneBy, taking, readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { excelSources, type Storage, type Sources } from './bindings.ts'
import type { Selection } from '../model/selection.ts'
import { readRange, tableAt, rangeRequired, type SelectedRange } from './range.ts'

export interface Request {
  readonly runtime?: { readonly load: (properties: string) => void; readonly enableEvents: unknown }
  readonly application?: {
    readonly load: (properties: string) => void
    readonly calculationMode: unknown
    readonly calculationState: unknown
  }
  readonly workbook: Storage & { readonly names?: WorkbookNames; readonly getSelectedRange: () => SelectedRange }
  readonly sync: () => Promise<unknown>
}
export interface ExcelRuntime {
  readonly run: <T>(perform: (context: Request) => Promise<T>) => Promise<T>
  readonly resume?: (context: unknown, remove: (request: Pick<Request, 'sync'>) => Promise<void>) => Promise<void>
}
type Scope = 'selection' | 'table' | { readonly name: string }
function scopeOf(snapshot: Selection): Scope {
  return snapshot.table ? 'table' : snapshot.definedName === undefined ? 'selection' : { name: snapshot.definedName }
}
interface Chart {
  readonly name: string
  readonly chartType: NativeType
}
const edit = oneBy('operation', [
  taking({ operation: Schema.Literal('excel.insertChart'), request: identity, type: registered }),
  taking({ operation: Schema.Literal('excel.bindRange'), request: identity, source }),
  taking({ operation: Schema.Literal('excel.relink'), request: identity, original: definition, target }),
  taking({ operation: Schema.Literal('excel.detach'), request: identity, definition }),
])
type Result = Chart | Definition | Source
export interface ExcelPane extends Sources, ExcelApproval, Projections, Reconciliation, Ownership, Reporting {
  readonly agent: AgentControls
  readonly standaloneFormats: readonly string[]
  readonly standalone: typeof standalone
  readonly recipes: readonly string[]
  readonly previewWindow: typeof previewWindow
  readonly compose: (snapshot: Selection, input: unknown, region?: unknown) => ReturnType<typeof pareto>
  readonly editChoices: readonly string[]
  readonly approveEdit: (snapshot: Selection, provider: HostProvider, input: unknown) => EditLease<Result> | Refusal
  readonly platform: string
  readonly writable: boolean
  readonly read: () => Promise<Selection | Refusal>
  readonly canReadName: boolean
  readonly readName: (name: string) => Promise<Selection | Refusal>
  readonly canReadTable: boolean
  readonly readTable: () => Promise<Selection | Refusal>
  readonly checkInsert: (preview: Selection, name: string) => Refusal | undefined
  readonly insert: (preview: Selection, type?: NativeType) => Promise<Chart | Refusal>
}

export async function openExcel(office?: OfficeRuntime, excel?: ExcelRuntime): Promise<ExcelPane | Refusal> {
  const unavailable = refuse('unsupported', 'Open this pane in Excel with ExcelApi 1.2 or later.')
  if (!office || !excel || typeof excel.run !== 'function') return unavailable
  try {
    const { host, platform } = await office.onReady()
    if (host !== 'Excel' || !office.context.requirements.isSetSupported('ExcelApi', '1.2')) return unavailable
    const writable = () => office.context.document.mode === 'readWrite'
    const log = approvalLog()
    let current: { readonly selection: Selection; readonly canCreate: boolean } | undefined
    const approved = (preview: Selection) => current !== undefined && preview === current.selection
    let revision = 0
    const supports14 = office.context.requirements.isSetSupported('ExcelApi', '1.4')
    const supports19 = office.context.requirements.isSetSupported('ExcelApi', '1.9')
    const visit = async <T>(
      scope: Scope,
      perform: (selection: Selection, range: SelectedRange, context: Request) => Promise<T | Refusal>,
    ): Promise<T | Refusal> => {
      return excel.run(async (context) => {
        if (typeof context.workbook.getSelectedRange !== 'function') return unavailable
        if (scope === 'table' && !supports19)
          return refuse('unsupported', 'Reading a whole table requires ExcelApi 1.9.')
        if (typeof scope === 'object' && !supports14) return refuse('unsupported', 'Named ranges require ExcelApi 1.4.')
        const selected = context.workbook.getSelectedRange()
        const target =
          scope === 'selection'
            ? undefined
            : scope === 'table'
              ? await tableAt(selected, () => context.sync())
              : await namedRange(context.workbook.names, selected, scope.name, () => context.sync())
        if (isRefusal(target)) return target
        const range = target?.range ?? selected
        const selection = await readRange(range, target?.verify ?? (() => context.sync()))
        if (isRefusal(selection)) return selection
        return perform(target ? frozen({ ...selection, ...target.identity }) : selection, range, context)
      })
    }
    const stale = refuse('changed_since', 'The preview has changed. Read the selection again.')
    const denied = refuse('not_allowed', 'This workbook is read-only.')
    const unsupported = refuse('unsupported', 'This Excel build cannot create a chart.')
    const resolveChart = (preview: Selection, type: string) => {
      const requested = nativeType(type)
      if (requested === undefined) return refuse('unsupported', 'Choose an available native Excel chart.')
      if (!current || preview !== current.selection) return stale
      if (!writable()) return denied
      if (!current.canCreate) return unsupported
      return checkNative(requested, preview) ?? requested
    }
    const checkInsert = (preview: Selection, type: string) => {
      const result = resolveChart(preview, type)
      return isRefusal(result) ? result : undefined
    }
    const insert =
      (allowed: () => boolean): ExcelPane['insert'] =>
      async (preview, type = 'ColumnClustered') => {
        const requested = resolveChart(preview, type)
        if (isRefusal(requested)) return requested
        const request = revision
        current = undefined
        const uncertain = refuse('locked', 'Check the worksheet for a new chart before trying again.')
        try {
          if (!allowed()) return denied
          return await visit<Chart>(scopeOf(preview), async (selection, range, context) => {
            if (request !== revision || JSON.stringify(selection) !== JSON.stringify(preview)) return stale
            const problem = checkNative(requested, selection)
            if (problem) return problem
            const charts = range.worksheet.charts
            if (typeof charts?.add !== 'function') return unsupported
            if (!allowed()) return denied
            const chart = charts.add(
              requested,
              range,
              requested === 'Bubble' || requested === 'XYScatter' ? 'Columns' : 'Auto',
            )
            chart.load('name,chartType')
            await context.sync()
            if (typeof chart.name !== 'string' || chart.name.trim() === '' || chart.chartType !== requested)
              return uncertain
            return { name: chart.name, chartType: requested }
          })
        } catch {
          return refuse('locked', 'Check the worksheet for a new chart before trying again.')
        }
      }
    const read = async (scope: Scope) => {
      const request = ++revision
      current = undefined
      try {
        const result = await visit(scope, async (selection, range) => ({
          selection,
          canCreate: typeof range.worksheet.charts?.add === 'function',
        }))
        if (revision !== request) return refuse('changed_since', 'A newer selection was requested.')
        if (isRefusal(result)) return result
        current = result
        return result.selection
      } catch {
        return refuse('invalid', 'Excel could not read the selection. Select one rectangle and try again.')
      }
    }
    const editChoices = edit.members
      .map((option) => option.fields.operation.literal)
      .filter((name) => supports14 || name === 'excel.insertChart')
    return {
      agent: log.controls,
      standaloneFormats: ['pptx'],
      standalone: (snapshot, input) =>
        approved(snapshot) ? standalone(snapshot, input) : refuse('changed_since', 'Read the selection again.'),
      recipes: ['CP04'],
      previewWindow: (snapshot, region) =>
        approved(snapshot) ? previewWindow(snapshot, region) : refuse('changed_since', 'Read the selection again.'),
      compose(snapshot, input, region) {
        if (!approved(snapshot)) return refuse('changed_since', 'Read the selection again.')
        const view = region === undefined ? snapshot : previewWindow(snapshot, region)
        return isRefusal(view) ? view : pareto(view, input)
      },
      ...excelApproval(
        log,
        () => current?.selection,
        (snapshot) => visit<Selection>(scopeOf(snapshot), async (value) => value),
      ),
      ...excelSources(log, excel, supports14, writable, approved),
      ...ownership(log, excel, office.context.requirements.isSetSupported('ExcelApi', '1.7'), writable),
      ...managed(excel, supports19, writable, approved),
      ...reporting(log, excel, supports14 && supports19, writable),
      ...reconciliation(log, excel, supports14 && supports19),
      platform: platform ?? 'Unknown platform',
      get writable() {
        return writable()
      },
      canReadTable: supports19,
      canReadName: supports14,
      read: () => read('selection'),
      readTable: () => read('table'),
      readName: (name) => read({ name }),
      checkInsert,
      insert: insert(writable),
      get editChoices() {
        return writable() ? [...editChoices] : []
      },
      approveEdit(snapshot, provider, input) {
        const parsed = readAs(edit, input)
        if (Result.isFailure(parsed)) return refuse('invalid', 'Check the Excel operation and arguments.')
        const action = parsed.success
        if (!approved(snapshot) || !writable() || !editChoices.includes(action.operation))
          return refuse('not_allowed', 'Review this selection in an editable workbook.')
        if (scopeOf(snapshot) !== 'selection' && action.operation !== 'excel.insertChart') return rangeRequired()
        if (action.operation === 'excel.insertChart') {
          const problem = checkInsert(snapshot, action.type)
          if (problem) return problem
        }
        const instance =
          action.operation === 'excel.insertChart'
            ? undefined
            : action.operation === 'excel.bindRange'
              ? action.source.instance
              : action.operation === 'excel.relink'
                ? action.target.instance
                : action.definition.instance
        return editLease<Result>(log, provider, action, instance, async (live) => {
          const allowed = () => writable() && live()
          if (action.operation === 'excel.insertChart') return insert(allowed)(snapshot, action.type)
          const sources = excelSources(log, excel, supports14, allowed, approved, snapshot)
          if (action.operation === 'excel.detach') return sources.detach(action.definition)
          const mapped =
            action.operation === 'excel.relink'
              ? await sources.copy(snapshot, action.original, action.target)
              : await sources.bind(snapshot, action.source)
          return isRefusal(mapped) ? mapped : mapped.definition
        })
      },
    }
  } catch {
    return refuse('unsupported', 'Excel could not initialize this pane.')
  }
}
