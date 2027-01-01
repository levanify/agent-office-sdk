import { inHost, synced, type Asked } from '../model/host-call.ts'
import { Effect, Result } from 'effect'
import type { ApprovalLog } from '../model/activity.ts'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { editLease, type EditLease } from '../model/edit-lease.ts'
import {
  action,
  compatible,
  conflict,
  planTitle,
  type Change,
  type ChartResult,
  type ChartTarget,
} from '../model/ownership.ts'
import type { HostProvider } from '../model/read-lease.ts'
import type { ExcelRuntime, Request } from './excel.ts'

export interface ChartProvider extends HostProvider {
  readonly inspect: (target: ChartTarget) => unknown
}

export interface Ownership {
  readonly chartChoices: readonly string[]
  readonly approveChart: (provider: ChartProvider, input: unknown) => EditLease<ChartResult> | Refusal
}

export interface NativeObject {
  readonly id: unknown
  readonly chartType: unknown
  readonly name: unknown
  readonly load: (properties: string) => void
  readonly title?: {
    readonly text: unknown
    readonly visible: unknown
    readonly load: (properties: string) => void
    readonly set: (properties: { readonly text: string }) => void
  }
}

const unsupported = () => refuse('unsupported', 'Choose a verified, plain native title on ExcelApi 1.7 or later.')
const uncertain = () => refuse('locked', 'Check the native title and saved revision before retrying.')

function apply(context: Request, change: Change, key: string, check: () => boolean): Asked<ChartResult | Refusal> {
  return Effect.gen(function* () {
    const { workbook } = context
    const sheet = workbook.getSelectedRange().worksheet
    const { settings } = workbook,
      { charts } = sheet
    if (!settings || typeof charts?.load !== 'function') return unsupported()
    const { expected } = change
    const record = settings.getItemOrNullObject(key)
    record.load('value')
    sheet.load('id')
    charts.load('items/id,items/name,items/chartType')
    yield* synced(context)
    if (sheet.id !== expected.sheet) return conflict()
    if (!charts.items) return unsupported()
    const candidates = charts.items.filter((item) => item.id === expected.id)
    const chart = candidates[0]
    if (!chart)
      return charts.items.some((item) => item.name === expected.name)
        ? conflict()
        : refuse('deleted', 'The original chart was removed.')
    const same = () => chart.id === expected.id && chart.name === expected.name && chart.chartType === expected.kind
    if (candidates.length !== 1 || !same()) return conflict()
    const plan = planTitle(change, record.isNullObject ? undefined : record.value, record.isNullObject)
    if (isRefusal(plan)) return plan
    const { title } = chart
    if (typeof title?.load !== 'function' || typeof title.set !== 'function') return unsupported()
    const shown = (text: string) => title.visible === true && title.text === text
    title.load('text,visible')
    chart.load('id,name,chartType')
    yield* synced(context)
    if (!same() || !shown(expected.title)) return conflict()
    if (!check()) return unsupported()
    if (change.operation === 'excel.applyChartEdit') {
      title.set({ text: change.title })
      title.load('text,visible')
      chart.load('id,name,chartType')
      yield* synced(context)
      if (!same() || !shown(change.title) || !check()) return uncertain()
    }
    const encoded = JSON.stringify(plan.chart)
    settings.add(key, encoded)
    const saved = settings.getItemOrNullObject(key)
    saved.load('value')
    yield* synced(context)
    return saved.isNullObject || saved.value !== encoded ? uncertain() : plan
  })
}

export function ownership(
  log: ApprovalLog,
  runtime: ExcelRuntime,
  supported: boolean,
  writable: () => boolean,
): Ownership {
  const busy = new Set<string>()
  return {
    get chartChoices() {
      return supported && writable() ? action.members.map((operation) => operation.fields.operation.literal) : []
    },
    approveChart(provider, input) {
      if (!supported || typeof provider.inspect !== 'function') return unsupported()
      if (!writable()) return refuse('not_allowed', 'This workbook is read-only.')
      const parsed = readAs(action, input)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Check the chart identity, title and revision.')
      const change = parsed.success
      const { instance, sheet, id } = change.expected
      const key = 'AgentOffice.title.' + JSON.stringify([sheet, id])
      return editLease<ChartResult>(log, provider, { ...change, selection: id }, instance, (live) => {
        const check = () =>
          compatible(change.expected, provider.inspect({ instance, sheet, id })) && writable() && live()
        if (!check()) return Effect.succeed(unsupported())
        if (busy.has(key)) return Effect.succeed(uncertain())
        busy.add(key)
        return Effect.ensuring(
          inHost(runtime, (context) => apply(context, change, key, check)),
          Effect.sync(() => busy.delete(key)),
        )
      })
    },
  }
}
