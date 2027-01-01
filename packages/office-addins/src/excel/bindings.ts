import { answered, inHost, orRefused, synced, type Asked } from '../model/host-call.ts'
import { savedJson } from '../model/saved-json.ts'
import type { ApprovalLog } from '../model/activity.ts'
import { Effect, Result, Schema } from 'effect'
import { approvedReads, type HostProvider, type ReadLease } from '../model/read-lease.ts'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import {
  cloned,
  definition,
  identity,
  mapSource,
  resolveSource,
  type Definition,
  type Mapped,
  type Source,
  type Target,
} from '../model/source.ts'
import type { Selection } from '../model/selection.ts'
import { rangeRequired, readRange, type SelectedRange } from './range.ts'
import type { ExcelRuntime, Request } from './excel.ts'

interface Item {
  readonly isNullObject: boolean
  readonly load: (properties: string) => void
  readonly delete: () => void
}
interface Binding extends Item {
  readonly onDataChanged?: {
    readonly add: (handler: () => Promise<void>) => { readonly context: unknown; readonly remove: () => void }
  }
  readonly type: string
  readonly getRange: () => SelectedRange
}
export interface Storage {
  readonly settings?: {
    readonly getItemOrNullObject: (key: string) => Item & { readonly value: unknown }
    readonly add: (key: string, value: string) => void
  }
  readonly bindings?: {
    readonly getItemOrNullObject: (id: string) => Binding
    readonly add: (range: SelectedRange, type: 'Range', id: string) => void
  }
}
export interface Sources {
  readonly approveBindings: (provider: HostProvider, ids: unknown) => ReadLease<readonly Definition[]> | Refusal
  readonly canBind: boolean
  readonly bind: (preview: Selection, input: Source) => Promise<Mapped | Refusal>
  readonly copy: (preview: Selection, original: Definition, target: Target) => Promise<Mapped | Refusal>
  readonly reopen: (instance: string, binding: string) => Promise<Mapped | Refusal>
  readonly detach: (expected: Definition) => Promise<Source | Refusal>
}
type Work<Call> = Call extends (...given: infer Given) => Promise<infer Answer>
  ? (...given: Given) => Asked<Answer>
  : Call
export type SourceWork = { readonly [Name in keyof Sources]: Work<Sources[Name]> }

const page = Schema.Array(identity).check(
  Schema.isMinLength(1),
  Schema.isMaxLength(100),
  Schema.makeFilter((ids) => new Set(ids).size === ids.length),
)
const changed = () => refuse('changed_since', 'Review the workbook, source mapping and binding before continuing.')
const denied = () => refuse('not_allowed', 'This workbook is read-only.')
const unsupported = () => refuse('unsupported', 'Source bindings require ExcelApi 1.4 and workbook settings.')
const nameOf = (binding: string) => 'AgentOffice.' + binding

function parseDefinition(value: unknown): Definition | Refusal {
  if (typeof value === 'string' && value.length <= 32768) {
    const json = savedJson(value)
    if (Result.isFailure(json)) return refuse('invalid', 'The saved mapping is unreadable.')
    const parsed = readAs(definition, json.success)
    if (Result.isSuccess(parsed)) return parsed.success
  }
  return refuse('unsupported', 'Leave this mapping intact and check the add-in version.')
}

interface Bound {
  readonly state: 'bound'
  readonly saved: Definition
  readonly item: Binding
  readonly record: Item
}
type Slot = ({ readonly state: 'empty'; readonly key: string } & Required<Storage>) | Bound

export function resolve(context: Request, binding: string): Asked<Slot | Refusal> {
  return Effect.gen(function* () {
    const { settings, bindings } = context.workbook
    if (!settings || !bindings) return unsupported()
    const key = nameOf(binding)
    const item = bindings.getItemOrNullObject(key),
      record = settings.getItemOrNullObject(key)
    item.load('type')
    record.load('value')
    yield* synced(context)
    if (record.isNullObject && item.isNullObject) return { state: 'empty', settings, bindings, key }
    if (record.isNullObject) return changed()
    if (item.isNullObject) return refuse('deleted', 'The source binding was removed. Remap it to continue.')
    const saved = parseDefinition(record.value)
    if (isRefusal(saved)) return saved
    if (saved.binding !== binding || item.type !== 'Range') return changed()
    return { state: 'bound', saved, item, record }
  })
}

function confirmBound(context: Request, saved: Definition) {
  return Effect.gen(function* () {
    const latest = yield* resolve(context, saved.binding)
    if (isRefusal(latest) || latest.state !== 'bound' || JSON.stringify(latest.saved) !== JSON.stringify(saved))
      return changed()
    return undefined
  })
}

function readBound(context: Request, slot: Bound) {
  return readRange(slot.item.getRange(), () => confirmBound(context, slot.saved))
}

export function settled(context: Request, saved: Definition): Asked<Mapped | Refusal | 'stale'> {
  return Effect.gen(function* () {
    const application = context.application
    if (typeof application?.load !== 'function') return refuse('unsupported', 'Excel cannot check calculation status.')
    const ready = () => application.calculationMode === 'Automatic' && application.calculationState === 'Done'
    application.load('calculationMode,calculationState')
    const slot = yield* resolve(context, saved.binding)
    if (isRefusal(slot)) return slot
    if (slot.state !== 'bound' || JSON.stringify(saved) !== JSON.stringify(slot.saved)) return changed()
    if (!ready()) return 'stale'
    const states: boolean[] = []
    const fresh = yield* readRange(slot.item.getRange(), () =>
      Effect.gen(function* () {
        application.load('calculationMode,calculationState')
        const failure = yield* confirmBound(context, saved)
        states.push(ready())
        return failure
      }),
    )
    if (isRefusal(fresh)) return fresh
    return states.includes(false) ? 'stale' : mapSource(saved, fresh)
  })
}

export function excelSources(
  log: ApprovalLog,
  runtime: ExcelRuntime,
  supported: boolean,
  writable: () => boolean,
  approved: (preview: Selection) => boolean,
  reviewed?: Selection,
): SourceWork {
  function run<T>(action: (context: Request) => Asked<T | Refusal>): Asked<T | Refusal> {
    if (!supported) return Effect.succeed(unsupported())
    return orRefused(inHost(runtime, action), () =>
      refuse('locked', 'Check the binding and settings in Excel before retrying.'),
    )
  }
  function bind(preview: Selection, input: Source, prior?: Definition) {
    return run<Mapped>((context) =>
      Effect.gen(function* () {
        if (!writable()) return denied()
        if (preview.table || preview.definedName !== undefined) return rangeRequired()
        if (!approved(preview)) return changed()
        const saved = resolveSource(input, preview)
        if (isRefusal(saved)) return saved
        const mapped = mapSource(saved, preview)
        if (isRefusal(mapped)) return mapped
        const encoded = JSON.stringify(saved)
        if (encoded.length > 32768) return refuse('unsupported', 'Choose fewer columns for this mapping.')
        if (prior) {
          const previous = yield* resolve(context, prior.binding)
          if (
            isRefusal(previous) ||
            previous.state !== 'bound' ||
            JSON.stringify(previous.saved) !== JSON.stringify(prior)
          )
            return changed()
        }
        const slot = yield* resolve(context, saved.binding)
        if (isRefusal(slot)) return slot
        if (slot.state === 'bound' && JSON.stringify(slot.saved) !== encoded) return changed()
        if (slot.state === 'bound') {
          const bound = yield* readBound(context, slot)
          if (isRefusal(bound)) return bound
          return approved(preview) && JSON.stringify(bound) === JSON.stringify(preview) ? mapped : changed()
        }
        const range = context.workbook.getSelectedRange()
        const fresh = yield* readRange(range, () => synced(context))
        if (isRefusal(fresh)) return fresh
        if (!approved(preview) || JSON.stringify(fresh) !== JSON.stringify(preview)) return changed()
        if (!writable()) return denied()
        const reservation = () =>
          Effect.gen(function* () {
            const item = slot.bindings.getItemOrNullObject(slot.key),
              record = slot.settings.getItemOrNullObject(slot.key)
            item.load('type')
            record.load('value')
            yield* synced(context)
            if (!writable()) return denied()
            if (!approved(preview) || item.isNullObject || item.type !== 'Range' || !record.isNullObject)
              return changed()
            return item
          })
        slot.bindings.add(range, 'Range', slot.key)
        const item = yield* reservation()
        if (isRefusal(item)) return item
        const reserved = yield* readRange(item.getRange(), reservation)
        if (isRefusal(reserved)) return reserved
        if (!approved(preview) || JSON.stringify(reserved) !== JSON.stringify(preview)) return changed()
        if (!writable()) return denied()
        slot.settings.add(slot.key, encoded)
        const failure = yield* confirmBound(context, saved)
        if (!writable()) return denied()
        if (failure || !approved(preview)) return changed()
        return mapped
      }),
    )
  }
  return {
    canBind: supported,
    bind,
    approveBindings(provider, ids) {
      if (!supported) return unsupported()
      const parsed = readAs(page, ids)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Approve up to 100 distinct binding IDs.')
      const list = (instance: string) =>
        run<readonly Definition[]>((context) =>
          Effect.gen(function* () {
            const { settings, bindings } = context.workbook
            if (!settings || !bindings) return unsupported()
            const slots = parsed.success.map((id) => {
              const record = settings.getItemOrNullObject(nameOf(id)),
                item = bindings.getItemOrNullObject(nameOf(id))
              record.load('value')
              item.load('type')
              return { id, item, record }
            })
            yield* synced(context)
            const matches: Definition[] = []
            for (const { id, item, record } of slots) {
              if (record.isNullObject || item.isNullObject || item.type !== 'Range') continue
              const saved = parseDefinition(record.value)
              if (!isRefusal(saved) && saved.instance === instance && saved.binding === id) matches.push(saved)
            }
            return matches
          }),
        )
      return approvedReads(log, provider, new Map([['excel.listBindings', list]]))
    },
    copy(preview, original, target) {
      const copy = cloned(original, target)
      return isRefusal(copy) ? Effect.succeed(copy) : bind(preview, copy.source, copy.prior)
    },
    reopen(instance, binding) {
      return run<Mapped>((context) =>
        Effect.gen(function* () {
          if (Result.isFailure(readAs(identity, instance)) || Result.isFailure(readAs(identity, binding)))
            return refuse('invalid', 'Check the workbook and binding IDs.')
          const slot = yield* resolve(context, binding)
          if (isRefusal(slot)) return slot
          if (slot.state === 'empty') return refuse('deleted', 'No saved source.')
          if (slot.saved.instance !== instance) return changed()
          const fresh = yield* readBound(context, slot)
          return isRefusal(fresh) ? fresh : mapSource(slot.saved, fresh)
        }),
      )
    },
    detach(expected) {
      return run<Source>((context) =>
        Effect.gen(function* () {
          if (!writable()) return denied()
          const parsed = readAs(definition, expected)
          if (Result.isFailure(parsed)) return refuse('invalid', 'Check the expected mapping.')
          const slot = yield* resolve(context, parsed.success.binding)
          if (isRefusal(slot)) return slot
          if (slot.state === 'empty' || JSON.stringify(slot.saved) !== JSON.stringify(parsed.success)) return changed()
          const snapshot = yield* readBound(context, slot)
          if (isRefusal(snapshot)) return snapshot
          if (reviewed && (!approved(reviewed) || JSON.stringify(snapshot) !== JSON.stringify(reviewed)))
            return changed()
          if (snapshot.sheetId !== slot.saved.sheet) return changed()
          if (!writable()) return denied()
          slot.item.delete()
          slot.record.delete()
          const remaining = yield* resolve(context, slot.saved.binding)
          if (isRefusal(remaining) || remaining.state !== 'empty') return changed()
          const { instance, chart, binding, key, values } = slot.saved
          return {
            instance,
            chart,
            binding,
            key,
            values,
            restore: { sheet: snapshot.sheetId, row: snapshot.row, column: snapshot.column },
          }
        }),
      )
    },
  }
}
export const promised = (work: SourceWork): Sources => ({
  canBind: work.canBind,
  approveBindings: work.approveBindings,
  bind: (preview, input) => answered(work.bind(preview, input)),
  copy: (preview, original, target) => answered(work.copy(preview, original, target)),
  reopen: (instance, binding) => answered(work.reopen(instance, binding)),
  detach: (expected) => answered(work.detach(expected)),
})
