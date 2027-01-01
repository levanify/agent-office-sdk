import { answered, inHost, orRefused, synced, type Asked } from '../model/host-call.ts'
import { savedJson } from '../model/saved-json.ts'
import { Effect, Result } from 'effect'
import { intactPng } from '../model/png.ts'
import { readAs, isRefusal, refuse, type Refusal } from '@office/core'
import type { Plot } from '../model/advanced.ts'
import {
  journal,
  memberIds,
  placementOf,
  projectionId,
  projectModel,
  recovered,
  type Placement,
  type Journal,
  type Projection,
} from '../model/projection.ts'
import type { Selection } from '../model/selection.ts'
import { identity } from '../model/source.ts'
import type { ExcelRuntime, Request } from './excel.ts'
import { rangeRequired, readRange } from './range.ts'
import { matches, place, properties, stage } from './shapes.ts'

export interface Projections {
  readonly projections: readonly string[]
  readonly project: (
    preview: Selection,
    request: unknown,
    render: (plot: Plot) => string,
  ) => Promise<Projection | Refusal>
  readonly stored: (chart: string) => Promise<Projection | Refusal>
  readonly restore: (chart: string, request: string) => Promise<Projection | Refusal>
}
const unsupported = () => refuse('unsupported', 'Managed worksheet output requires ExcelApi 1.9 and workbook settings.')
const conflict = () => refuse('changed_since', 'Review the chart and worksheet before replacing this view.')
const denied = () => refuse('not_allowed', 'This workbook is read-only.')
const interrupted = () => refuse('locked', 'Inspect the last saved chart and any staged shapes before retrying.')

function decode(text: unknown): Journal | Refusal {
  if (typeof text !== 'string' || text.length > 32768) return unsupported()
  const json = savedJson(text)
  if (Result.isFailure(json)) return refuse('invalid', 'The chart definition is damaged.')
  const data = readAs(journal, json.success)
  return Result.isSuccess(data) ? data.success : unsupported()
}

function resolve(context: Request, chart: string, writable: () => boolean, approved?: () => boolean) {
  return Effect.gen(function* () {
    const range = context.workbook.getSelectedRange(),
      sheet = range.worksheet
    const settings = context.workbook.settings,
      shapes = sheet.shapes
    if (!settings || !shapes) return unsupported()
    const key = 'AgentOffice.Chart.' + chart,
      item = settings.getItemOrNullObject(key)
    sheet.load('id')
    item.load('value')
    yield* synced(context)
    let observed = item.isNullObject ? undefined : item.value
    const saved: Journal | Refusal = item.isNullObject ? { version: 1, current: null, pending: null } : decode(observed)
    if (isRefusal(saved)) return saved
    const extra = saved.staged ?? saved.retiring
    if (extra && (extra.model.chart !== chart || extra.model.sheet !== sheet.id)) return conflict()
    const previous = saved.current
    if (previous && (previous.model.chart !== chart || previous.model.sheet !== sheet.id)) return conflict()
    const old = previous ? shapes.getItemOrNullObject(previous.object) : undefined
    if (old && previous) {
      old.load(properties)
      yield* synced(context)
      if (old.isNullObject) return refuse('deleted', 'The saved chart object is missing.')
      if (old.visible !== true || !(yield* matches(old, previous, () => synced(context)))) return conflict()
    }
    const check = () =>
      Effect.gen(function* () {
        const latest = settings.getItemOrNullObject(key)
        latest.load('value')
        yield* synced(context)
        if (!writable()) return denied()
        if (approved && !approved()) return conflict()
        if (latest.isNullObject) return observed === undefined ? undefined : interrupted()
        return observed !== undefined && latest.value === observed ? undefined : conflict()
      })
    const save = (record: Journal) =>
      Effect.gen(function* () {
        const text = JSON.stringify(record)
        if (text.length > 32768) return unsupported()
        const failure = yield* check()
        if (failure) return failure
        settings.add(key, text)
        yield* synced(context)
        observed = text
        return record.staged || record.pending === null ? yield* check() : undefined
      })
    const remove = (expected: Placement) =>
      Effect.gen(function* () {
        const candidate = shapes.getItemOrNullObject(expected.object)
        candidate.load(properties)
        const failure = yield* check()
        if (failure) return failure
        if (candidate.isNullObject) return undefined
        if (!(yield* matches(candidate, expected, () => synced(context)))) return conflict()
        if (expected.members) {
          const changed = yield* check()
          if (changed) return changed
        }
        candidate.delete()
        yield* synced(context)
        return undefined
      })
    return { range, shapes, saved, extra, save, remove }
  })
}

export function managed(
  runtime: ExcelRuntime,
  supported: boolean,
  writable: () => boolean,
  approved: (preview: Selection) => boolean,
): Projections {
  let writing = false
  const attempt = (write: boolean, action: (context: Request) => Asked<Projection | Refusal>) =>
    Effect.suspend(() => {
      if (!supported) return Effect.succeed(unsupported())
      if (writing) return Effect.succeed(interrupted())
      if (write) writing = true
      return Effect.ensuring(
        orRefused(
          Effect.suspend(() => (write && !writable() ? Effect.succeed(denied()) : inHost(runtime, action))),
          () => refuse('locked', 'Inspect the last saved chart and staged shapes after an interrupted host request.'),
        ),
        Effect.sync(() => {
          if (write) writing = false
        }),
      )
    })
  const run = (write: boolean, action: (context: Request) => Asked<Projection | Refusal>) =>
    answered(attempt(write, action))
  return {
    projections: supported ? ['image', 'group'] : [],
    stored: (chart) =>
      run(false, (context) =>
        Effect.gen(function* () {
          if (Result.isFailure(readAs(identity, chart))) return refuse('invalid', 'Choose a saved chart.')
          const result = yield* resolve(context, chart, writable)
          return isRefusal(result) ? result : recovered(result.saved)
        }),
      ),
    restore: (chart, request) =>
      run(true, (context) =>
        Effect.gen(function* () {
          if (Result.isFailure(readAs(identity, chart)) || Result.isFailure(readAs(identity, request)))
            return conflict()
          const slot = yield* resolve(context, chart, writable)
          if (isRefusal(slot)) return slot
          if (slot.saved.pending !== request) return conflict()
          if (!writable()) return denied()
          if (slot.extra) {
            const failure = yield* slot.remove(slot.extra)
            if (failure) return failure
          }
          if (!writable()) return denied()
          const restored: Journal = { version: 1, current: slot.saved.current, pending: null }
          return (yield* slot.save(restored)) ?? recovered(restored)
        }),
      ),
    project: (preview, request, render) =>
      run(true, (context) =>
        Effect.gen(function* () {
          if (preview.table || preview.definedName !== undefined) return rangeRequired()
          if (!approved(preview)) return conflict()
          const plan = projectModel(request, preview)
          if (isRefusal(plan)) return plan
          const { definition, plot } = plan
          const slot = yield* resolve(context, definition.chart, writable, () => approved(preview))
          if (isRefusal(slot)) return slot
          const { shapes, saved, save, range } = slot
          if (saved.pending !== null) return interrupted()
          const previous = saved.current?.model
          if (previous?.request === definition.request)
            return JSON.stringify(previous) === JSON.stringify(definition) ? recovered(saved) : conflict()
          if (definition.expected !== (previous ? previous.expected + 1 : 0)) return conflict()
          const fresh = yield* readRange(range, () => synced(context))
          if (isRefusal(fresh)) return fresh
          if (!approved(preview) || JSON.stringify(preview) !== JSON.stringify(fresh)) return conflict()
          const png = definition.strategy === 'image' ? render(plot) : ''
          if (definition.strategy === 'image' && !intactPng(png))
            return refuse('invalid', 'Render the preview as a PNG up to 3 MB.')
          if (!writable()) return denied()
          const reservation = yield* save({ ...saved, pending: definition.request })
          if (reservation) return reservation
          if (!writable() || !approved(preview)) return interrupted()
          const created = stage(shapes, definition, plot, png)
          if (isRefusal(created)) return (yield* save(saved)) ?? created
          const candidate = created.shape
          candidate.set({ visible: false })
          candidate.load('id')
          yield* synced(context)
          if (!writable() || Result.isFailure(readAs(projectionId, candidate.id))) return interrupted()
          place(candidate, definition)
          yield* synced(context)
          const members = readAs(
            memberIds,
            candidate.type === 'Group' && candidate.group ? created.members?.map((mark) => mark.id) : undefined,
          )
          if (Result.isFailure(members)) return interrupted()
          const current = { object: candidate.id, model: definition, members: members.success }
          if (!writable() || !approved(preview) || !(yield* matches(candidate, current, () => synced(context))))
            return interrupted()
          const staged = placementOf(current)
          const staging = yield* save({ ...saved, pending: definition.request, staged })
          if (staging) return staging
          if (!writable() || !approved(preview)) return interrupted()
          candidate.set({ visible: true })
          candidate.load(properties)
          yield* synced(context)
          if (
            !writable() ||
            !approved(preview) ||
            candidate.visible !== true ||
            !(yield* matches(candidate, current, () => synced(context)))
          )
            return interrupted()
          const complete: Journal = { version: 1, current, pending: null }
          if (saved.current) {
            const retiring = placementOf(saved.current)
            const retirement = yield* save({ ...complete, pending: definition.request, retiring })
            if (retirement) return retirement
            const failure = yield* slot.remove(retiring)
            if (failure) return failure
          }
          return (yield* save(complete)) ?? recovered(complete)
        }),
      ),
  }
}
