import { answered, asked, inHost, orRefused, synced, type Asked } from '../model/host-call.ts'
import { approvalLog, type AgentControls } from '../model/activity.ts'
import { intactPng } from '../model/png.ts'
import { editLease, type EditLease } from '../model/edit-lease.ts'
import { duringReview, readLease, type HostProvider, type ReadLease } from '../model/read-lease.ts'
import { oneBy, taking, readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { Effect, Result, Schema } from 'effect'
import { identity } from '../model/source.ts'
import type { OfficeRuntime } from '../model/office.ts'

interface Shape {
  readonly id: string
  readonly name: string
  readonly type: string
  readonly load: (fields?: string) => void
  readonly getParentSlide?: () => { readonly id: unknown; readonly load: (fields: string) => void }
  readonly fill: { readonly setImage: (data: string) => void }
}
interface Collection<T> {
  readonly load: (fields: string) => void
  readonly items: readonly T[]
}
interface Slide {
  readonly id: string
  readonly setSelectedShapes: (ids: readonly string[]) => void
}
interface Presentation {
  readonly getSelectedSlides: () => Collection<Slide>
  readonly getSelectedShapes: () => Collection<Shape>
  readonly bindings?: Collection<{ readonly id: string }> & {
    readonly add: (shape: Shape, type: 'Shape', id: string) => void
    readonly getItem: (id: string) => { readonly getShape: () => Shape }
  }
}
interface Request {
  readonly presentation: Presentation
  readonly sync: () => Promise<unknown>
}
export interface PowerPointRuntime {
  readonly run: <T>(action: (context: Request) => Promise<T>) => Promise<T>
}

const objectId = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255))
const selection = Schema.Struct({
  slide: objectId,
  shapes: Schema.Array(
    Schema.Struct({ id: objectId, name: Schema.String, type: Schema.String.check(Schema.isMinLength(1)) }),
  ).check(Schema.isMaxLength(500)),
})
const link = taking({ slide: objectId, shape: objectId, binding: identity })
type Selected = typeof selection.Type
type Bound = typeof link.Type
const edit = oneBy('operation', [
  taking({ operation: Schema.Literal('powerpoint.select'), request: identity }),
  taking({ operation: Schema.Literal('powerpoint.repair'), request: identity, binding: identity }),
  taking({
    operation: Schema.Literal('powerpoint.refresh'),
    request: identity,
    binding: identity,
    image: Schema.String.check(Schema.makeFilter(intactPng)),
  }),
])
export interface Companion {
  readonly agent: AgentControls
  readonly editChoices: readonly string[]
  readonly approveEdit: (
    snapshot: Selected,
    provider: HostProvider,
    input: unknown,
  ) => EditLease<Selected | Bound> | Refusal
  readonly readChoices: readonly string[]
  readonly approveRead: (selection: Selected, provider: HostProvider) => ReadLease<Selected> | Refusal
  readonly platform: string
  readonly supportsBindings: boolean
  readonly inspect: () => Promise<Selected | Refusal>
  readonly select: (snapshot: Selected) => Promise<Selected | Refusal>
  readonly bind: (snapshot: Selected, id: string) => Promise<Bound | Refusal>
  readonly refresh: (binding: Bound, image: string) => Promise<Bound | Refusal>
}
const changed = () => refuse('changed_since', 'Check the slide, shape and binding again.')
const denied = () => refuse('not_allowed', 'The presentation is read-only.')
const missing = () => refuse('unsupported', 'Shape binding requires PowerPointApi 1.8.')

function resolve(context: Request) {
  return Effect.gen(function* () {
    const slides = context.presentation.getSelectedSlides(),
      shapes = context.presentation.getSelectedShapes()
    slides.load('items/id')
    shapes.load('items/id,items/name,items/type')
    yield* synced(context)
    const slide = slides.items[0]
    if (slides.items.length !== 1 || !slide) return refuse('invalid', 'Select one slide.')
    const parsed = readAs(selection, { slide: slide.id, shapes: shapes.items })
    if (
      Result.isFailure(parsed) ||
      new Set(parsed.success.shapes.map((s) => s.id)).size !== parsed.success.shapes.length
    )
      return refuse('invalid', 'Select at most 500 distinct shapes.')
    return { slide, shapes: shapes.items, snapshot: parsed.success }
  })
}

function boundShape(context: Request, expected: Bound, operation: 'repair' | 'refresh') {
  return Effect.gen(function* () {
    const key = 'AgentOffice.' + expected.binding,
      bindings = context.presentation.bindings
    if (!bindings) return missing()
    const matches = (snapshot: Selected) =>
      snapshot.slide === expected.slide &&
      snapshot.shapes.length === 1 &&
      snapshot.shapes[0]?.id === expected.shape &&
      snapshot.shapes[0].type === 'GeometricShape'
    const count = () => bindings.items.filter((entry) => entry.id === key).length
    bindings.load('items/id')
    const current = yield* resolve(context)
    if (isRefusal(current)) return current
    const found = count()
    if (found === 0 && operation === 'refresh')
      return refuse('deleted', 'The shape binding is missing. Bind a replacement explicitly.')
    if (found !== 1 || !matches(current.snapshot)) return changed()
    const shape = bindings.getItem(key).getShape()
    const parent = typeof shape.getParentSlide === 'function' ? shape.getParentSlide() : undefined
    if (!parent && shape !== current.shapes[0])
      return refuse('unsupported', 'PowerPoint cannot verify the slide for this binding.')
    parent?.load('id')
    shape.load('id,type')
    bindings.load('items/id')
    const latest = yield* resolve(context)
    if (count() !== 1 || isRefusal(latest) || !matches(latest.snapshot) || (parent && parent.id !== expected.slide))
      return changed()
    if (shape.id !== expected.shape || shape.type !== 'GeometricShape') return changed()
    return shape
  })
}

interface Actions {
  readonly select: (snapshot: Selected) => Effect.Effect<Selected | Refusal>
  readonly bind: (snapshot: Selected, id: string) => Effect.Effect<Bound | Refusal>
  readonly refresh: (binding: Bound, image: string) => Effect.Effect<Bound | Refusal>
}
export function openPowerPoint(office?: OfficeRuntime, runtime?: PowerPointRuntime): Promise<Companion | Refusal> {
  const unsupported = refuse('unsupported', 'Open in PowerPoint with PowerPointApi 1.5 or later.')
  if (!office || !runtime || typeof runtime.run !== 'function') return Promise.resolve(unsupported)
  const opened: Asked<Companion | Refusal> = Effect.gen(function* () {
    const { host, platform } = yield* asked(() => office.onReady())
    const requirements = office.context.requirements
    if (host !== 'PowerPoint' || !requirements.isSetSupported('PowerPointApi', '1.5')) return unsupported
    const supportsBindings = requirements.isSetSupported('PowerPointApi', '1.8')
    const writable = () => office.context.document.mode === 'readWrite'
    const run = <T>(work: (context: Request) => Asked<T | Refusal>): Effect.Effect<T | Refusal> =>
      orRefused(inHost(runtime, work), () => refuse('locked', 'Check the presentation before retrying.'))
    const log = approvalLog()
    const operation = 'powerpoint.inspect'
    let reviewed: Selected | undefined
    let revision = 0
    const inspect = () =>
      run<Selected>((context) =>
        Effect.gen(function* () {
          const current = yield* resolve(context)
          return isRefusal(current) ? current : current.snapshot
        }),
      )
    const actions = (allowed: () => boolean): Actions => ({
      select: (snapshot) =>
        run<Selected>((context) =>
          Effect.gen(function* () {
            const parsed = readAs(selection, snapshot)
            if (Result.isFailure(parsed) || parsed.success.shapes.length === 0)
              return refuse('invalid', 'Choose shapes to select.')
            const current = yield* resolve(context)
            if (isRefusal(current)) return current
            if (current.slide.id !== parsed.success.slide) return changed()
            if (typeof current.slide.setSelectedShapes !== 'function') return unsupported
            if (!allowed()) return denied()
            current.slide.setSelectedShapes(parsed.success.shapes.map((shape) => shape.id))
            yield* synced(context)
            const after = yield* resolve(context)
            if (isRefusal(after)) return after
            const ids = new Set(after.snapshot.shapes.map((shape) => shape.id))
            return after.slide.id === parsed.success.slide &&
              ids.size === parsed.success.shapes.length &&
              parsed.success.shapes.every((s) => ids.has(s.id))
              ? after.snapshot
              : changed()
          }),
        ),
      bind: (snapshot, id) =>
        run<Bound>((context) =>
          Effect.gen(function* () {
            if (!supportsBindings || !context.presentation.bindings) return missing()
            if (!allowed()) return denied()
            if (Result.isFailure(readAs(identity, id)) || Result.isFailure(readAs(selection, snapshot)))
              return refuse('invalid', 'Choose a binding ID and a shape.')
            const bindings = context.presentation.bindings
            bindings.load('items/id')
            const current = yield* resolve(context)
            if (isRefusal(current)) return current
            const shape = current.shapes[0]
            if (!shape || current.shapes.length !== 1 || shape.type !== 'GeometricShape')
              return refuse('invalid', 'Select a single geometric shape for an image fill.')
            if (
              JSON.stringify(current.snapshot) !== JSON.stringify(snapshot) ||
              bindings.items.some((entry) => entry.id === 'AgentOffice.' + id)
            )
              return changed()
            if (!allowed()) return denied()
            const expected = frozen({ slide: current.slide.id, shape: shape.id, binding: id })
            bindings.add(shape, 'Shape', 'AgentOffice.' + id)
            const confirmed = yield* boundShape(context, expected, 'repair')
            if (!allowed()) return denied()
            return isRefusal(confirmed) ? confirmed : expected
          }),
        ),
      refresh: (target, image) =>
        run<Bound>((context) =>
          Effect.gen(function* () {
            if (!supportsBindings || !context.presentation.bindings) return missing()
            if (!allowed()) return denied()
            const parsed = readAs(link, target)
            if (Result.isFailure(parsed) || !intactPng(image))
              return refuse('invalid', 'Choose a bound shape and a PNG up to 3 MB.')
            const expected = parsed.success
            const shape = yield* boundShape(context, expected, 'refresh')
            if (isRefusal(shape)) return shape
            if (typeof shape.fill !== 'object' || typeof shape.fill.setImage !== 'function') return missing()
            if (!allowed()) return denied()
            shape.fill.setImage(image)
            yield* synced(context)
            return expected
          }),
        ),
    })
    const direct = actions(writable)
    const editChoices = edit.members
      .map((option) => option.fields.operation.literal)
      .filter((name) => supportsBindings || name === 'powerpoint.select')
    return {
      agent: log.controls,
      platform: platform ?? 'Unknown platform',
      supportsBindings,
      readChoices: [operation],
      inspect() {
        const request = ++revision
        reviewed = undefined
        const review = (result: Selected | Refusal) => {
          if (request !== revision) return changed()
          if (!isRefusal(result)) reviewed = result
          return result
        }
        return answered(Effect.map(inspect(), review))
      },
      approveRead(snapshot, provider) {
        if (!reviewed || reviewed !== snapshot) return changed()
        return readLease(
          log,
          duringReview(provider, () => reviewed === snapshot),
          snapshot,
          inspect,
          new Map([[operation, (source: Selected) => source]]),
        )
      },
      select: (snapshot) => answered(direct.select(snapshot)),
      bind: (snapshot, id) => answered(direct.bind(snapshot, id)),
      refresh: (binding, image) => answered(direct.refresh(binding, image)),
      get editChoices() {
        return writable() ? [...editChoices] : []
      },
      approveEdit(snapshot, provider, input) {
        const parsed = readAs(edit, input)
        if (Result.isFailure(parsed)) return refuse('invalid', 'Check the PowerPoint operation and arguments.')
        const action = parsed.success
        if (!reviewed || reviewed !== snapshot || !writable() || !editChoices.includes(action.operation))
          return denied()
        return editLease<Selected | Bound>(
          log,
          duringReview(provider, () => reviewed === snapshot),
          action,
          undefined,
          (live) => {
            const host = actions(() => writable() && live())
            if (action.operation === 'powerpoint.select') return host.select(snapshot)
            if (action.operation === 'powerpoint.repair') return host.bind(snapshot, action.binding)
            const shape = snapshot.shapes[0]
            if (!shape || snapshot.shapes.length !== 1) return Effect.succeed(changed())
            return host.refresh({ slide: snapshot.slide, shape: shape.id, binding: action.binding }, action.image)
          },
        )
      },
    }
  })
  return answered(orRefused(opened, () => refuse('unsupported', 'PowerPoint could not initialize this companion.')))
}
