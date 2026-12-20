import { intactPng } from '../model/png.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import type { Plot } from '../model/advanced.ts'
import { journal, placementOf, projectModel, recovered, type Placement, type Journal, type Projection } from '../model/projection.ts'
import type { Selection } from '../model/selection.ts'
import { identity } from '../model/source.ts'
import type { ExcelRuntime, Request } from './excel.ts'
import { rangeRequired, readRange } from './range.ts'
import { matches, place, properties, stage } from './shapes.ts'

export interface Projections {
  readonly projections: readonly string[]
  readonly project: (preview: Selection, request: unknown, render: (plot: Plot) => string) => Promise<Projection | Refusal>
  readonly stored: (chart: string) => Promise<Projection | Refusal>
  readonly restore: (chart: string, request: string) => Promise<Projection | Refusal>
}
const unsupported = () => refuse('unsupported', 'Managed worksheet output requires ExcelApi 1.9 and workbook settings.')
const conflict = () => refuse('changed_since', 'Review the chart and worksheet before replacing this view.')
const denied = () => refuse('not_allowed', 'This workbook is read-only.')
const interrupted = () => refuse('locked', 'Inspect the last saved chart and any staged shapes before retrying.')

function decode(text: unknown): Journal | Refusal {
  if (typeof text !== 'string' || text.length > 32768) return unsupported()
  try {
    const data = journal.safeParse(JSON.parse(text))
    return data.success ? data.data : unsupported()
  } catch {
    return refuse('invalid', 'The chart definition is damaged.')
  }
}

async function resolve(context: Request, chart: string) {
  const range = context.workbook.getSelectedRange(), sheet = range.worksheet
  const settings = context.workbook.settings, shapes = sheet.shapes
  if (!settings || !shapes) return unsupported()
  const key = 'AgentOffice.Chart.' + chart, item = settings.getItemOrNullObject(key)
  sheet.load('id')
  item.load('value')
  await context.sync()
  const saved: Journal | Refusal = item.isNullObject ? { version: 1, current: null, pending: null } : decode(item.value)
  if (isRefusal(saved)) return saved
  const extra = saved.staged ?? saved.retiring
  if (extra && (extra.model.chart !== chart || extra.model.sheet !== sheet.id)) return conflict()
  const previous = saved.current
  if (previous && (previous.model.chart !== chart || previous.model.sheet !== sheet.id)) return conflict()
  const old = previous ? shapes.getItemOrNullObject(previous.object) : undefined
  if (old && previous) {
    old.load(properties)
    await context.sync()
    if (old.isNullObject) return refuse('deleted', 'The saved chart object is missing.')
    if (!matches(old, previous) || old.visible !== true) return conflict()
  }
  const save = async (record: Journal) => {
    const text = JSON.stringify(record)
    if (text.length > 32768) return false
    settings.add(key, text)
    await context.sync()
    return true
  }
  const remove = async (expected: Placement, writable: () => boolean) => {
    const candidate = shapes.getItemOrNullObject(expected.object)
    candidate.load(properties)
    await context.sync()
    if (candidate.isNullObject) return undefined
    if (!matches(candidate, expected)) return conflict()
    if (!writable()) return denied()
    candidate.delete()
    await context.sync()
    return undefined
  }
  return { range, shapes, saved, extra, save, remove }
}

export function managed(runtime: ExcelRuntime, supported: boolean, writable: () => boolean, approved: (preview: Selection) => boolean): Projections {
  let writing = false
  async function run(write: boolean, action: (context: Request) => Promise<Projection | Refusal>) {
    if (!supported) return unsupported()
    if (writing) return interrupted()
    if (write) writing = true
    try {
      if (write && !writable()) return denied()
      return await runtime.run(action)
    } catch {
      return refuse('locked', 'Inspect the last saved chart and staged shapes after an interrupted host request.')
    } finally {
      if (write) writing = false
    }
  }
  return {
    projections: supported ? ['image', 'group'] : [],
    stored: (chart) => run(false, async (context) => {
      if (!identity.safeParse(chart).success) return refuse('invalid', 'Choose a saved chart.')
      const result = await resolve(context, chart)
      return isRefusal(result) ? result : recovered(result.saved)
    }),
    restore: (chart, request) => run(true, async (context) => {
      if (!identity.safeParse(chart).success || !identity.safeParse(request).success) return conflict()
      const slot = await resolve(context, chart)
      if (isRefusal(slot)) return slot
      if (slot.saved.pending !== request) return conflict()
      if (!writable()) return denied()
      if (slot.extra) {
        const failure = await slot.remove(slot.extra, writable)
        if (failure) return failure
      }
      if (!writable()) return denied()
      const restored: Journal = { version: 1, current: slot.saved.current, pending: null }
      if (!await slot.save(restored)) return unsupported()
      return recovered(restored)
    }),
    project: (preview, request, render) => run(true, async (context) => {
      if (preview.table || preview.definedName !== undefined) return rangeRequired()
      if (!approved(preview)) return conflict()
      const plan = projectModel(request, preview)
      if (isRefusal(plan)) return plan
      const { definition, plot } = plan
      const slot = await resolve(context, definition.chart)
      if (isRefusal(slot)) return slot
      const { shapes, saved, save, range } = slot
      if (saved.pending !== null) return interrupted()
      const previous = saved.current?.model
      if (previous?.request === definition.request) return JSON.stringify(previous) === JSON.stringify(definition) ? recovered(saved) : conflict()
      if (definition.expected !== (previous ? previous.expected + 1 : 0)) return conflict()
      const fresh = await readRange(range, () => context.sync())
      if (isRefusal(fresh)) return fresh
      if (!approved(preview) || JSON.stringify(preview) !== JSON.stringify(fresh)) return conflict()
      const png = definition.strategy === 'image' ? render(plot) : ''
      if (definition.strategy === 'image' && !intactPng(png)) return refuse('invalid', 'Render the preview as a PNG up to 3 MB.')
      if (!writable()) return denied()
      if (!await save({ ...saved, pending: definition.request })) return unsupported()
      if (!writable() || !approved(preview)) return interrupted()
      const candidate = stage(shapes, definition, plot, png)
      if (isRefusal(candidate)) {
        if (!await save(saved)) return interrupted()
        return candidate
      }
      candidate.set({ visible: false })
      candidate.load('id')
      await context.sync()
      if (!writable() || candidate.id === '') return interrupted()
      place(candidate, definition)
      await context.sync()
      const current = { object: candidate.id, model: definition }
      if (!writable() || !approved(preview) || !matches(candidate, current)) return interrupted()
      const staged = placementOf(candidate.id, definition)
      if (!await save({ ...saved, pending: definition.request, staged })) return interrupted()
      if (!writable() || !approved(preview)) return interrupted()
      candidate.set({ visible: true })
      candidate.load(properties)
      await context.sync()
      if (!writable() || !approved(preview) || candidate.visible !== true || !matches(candidate, current)) return interrupted()
      const complete: Journal = { version: 1, current, pending: null }
      if (saved.current) {
        const retiring = placementOf(saved.current.object, saved.current.model)
        if (!await save({ ...complete, pending: definition.request, retiring })) return interrupted()
        const failure = await slot.remove(retiring, writable)
        if (failure) return failure
      }
      if (!writable() || !await save(complete)) return interrupted()
      return recovered(complete)
    }),
  }
}
