import { mediaTrack, type Clip } from './media.ts'
import {
  effectsIn,
  lengthsOfPlayed,
  mediaNode,
  playCommand,
  playedBy,
  timingFromMedia,
  type MediaTiming,
} from './media-timing.ts'
import {
  at,
  child,
  element,
  elementsOf,
  everyElement,
  isElement,
  mapElements,
  withAttributes,
  withChildren,
  writeXml,
  type Element,
} from '@office/ooxml'
import { idOfShape, numberOfShape } from './shape-tree.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import { interactive, offsetAt, pathFrom, type MotionPath, type Point, type PathDetail } from './motion-path.ts'
import { shapeAddress } from './address.ts'
import type { DeckReader } from './deck.ts'
import type { SlideEntry } from './slides.ts'
import { timingOf } from './timing.ts'

export type BuildPhase = 'entrance' | 'emphasis' | 'exit'
export interface BuildInput {
  readonly at: string
  readonly phase: BuildPhase
  readonly durationMs: number
  readonly delayMs?: number
}
export interface BuildTiming {
  readonly phase: BuildPhase
  readonly durationMs: number
  readonly delayMs: number
  readonly order: number
  readonly startMs: number
}
export interface Build extends BuildTiming {
  readonly id: string
  readonly number: string
}
export interface Motion {
  readonly offset?: Point
  readonly atMs: number
  readonly opacity: number
  readonly scale: number
}
type Target = Pick<Build, 'number' | 'phase' | 'durationMs' | 'delayMs'>
type Clock = Readonly<Record<string, string | number | undefined>>
const waiting = (delay: number | 'indefinite', ...others: readonly Element[]): Element =>
  element('p:stCondLst', {}, [element('p:cond', { delay }), ...others])
const holding = (clock: Clock, start: Element, inside: readonly Element[]): Element =>
  element('p:par', {}, [element('p:cTn', { fill: 'hold', ...clock }, [start, element('p:childTnLst', {}, inside)])])
type Turn = 'afterEffect' | 'withEffect'
function activity(step: Target, nodeType: Turn, delay: number): Element {
  const { phase, number, durationMs } = step,
    aim = element('p:tgtEl', {}, [element('p:spTgt', { spid: number })]),
    behaves = (clock: Element, ...more: readonly Element[]) => element('p:cBhvr', {}, [clock, aim, ...more])
  const shown = (visibility: 'visible' | 'hidden', delay: number) =>
    element('p:set', {}, [
      behaves(
        element('p:cTn', { dur: 1, fill: 'hold' }, [waiting(delay)]),
        element('p:attrNameLst', {}, [element('p:attrName', {}, ['style.visibility'])]),
      ),
      element('p:to', {}, [element('p:strVal', { val: visibility })]),
    ])
  const fade = (transition: 'in' | 'out') =>
    element('p:animEffect', { transition, filter: 'fade' }, [behaves(element('p:cTn', { dur: durationMs }))])
  const effects = {
    entrance: () => [shown('visible', 0), fade('in')],
    exit: () => [fade('out'), shown('hidden', durationMs - 1)],
    emphasis: () => [
      element('p:animScale', {}, [
        behaves(element('p:cTn', { dur: Math.ceil(durationMs / 2), fill: 'hold', autoRev: 1 })),
        element('p:by', { x: 115000, y: 115000 }),
      ]),
    ],
  } as const
  const preset = { entrance: [10, 'entr'], exit: [10, 'exit'], emphasis: [6, 'emph'] } as const,
    [presetID, presetClass] = preset[phase]
  return holding({ presetID, presetClass, presetSubtype: 0, nodeType }, waiting(delay), effects[phase]())
}
function inOrder(steps: readonly Target[], played: readonly MediaTiming[]): readonly Element[] {
  let time = 0
  const starts = steps.map((step) => {
    const start = time
    time += step.delayMs + step.durationMs
    return { step, start }
  })
  if (played.length === 0)
    return starts.map(({ step, start }) => holding({}, waiting(start), [activity(step, 'afterEffect', step.delayMs)]))
  return [
    holding({}, waiting(0), [
      ...played.map((track, i) => holding(playedBy(i === 0), waiting(0), [playCommand(track)])),
      ...starts.map(({ step, start }) => activity(step, 'withEffect', start + step.delayMs)),
    ]),
  ]
}
const turn = (name: 'prev' | 'next', evt: 'onPrev' | 'onNext'): Element =>
  element('p:' + name + 'CondLst', {}, [
    element('p:cond', { evt, delay: 0 }, [element('p:tgtEl', {}, [element('p:sldTgt')])]),
  ])
const numbered = (tree: Element, from: number): Element => {
  let next = from
  const walk = (one: Element): Element => {
    const own = one.name === 'p:cTn' ? withAttributes(one, { id: next++ }) : one
    return withChildren(
      own,
      own.children.map((inside) => (isElement(inside) ? walk(inside) : inside)),
    )
  }
  return walk(tree)
}
export function buildTree(
  steps: readonly Target[],
  paths: readonly MotionPath[],
  media: readonly MediaTiming[] = [],
): Element | undefined {
  if (steps.length === 0 && paths.length === 0 && media.length === 0) return undefined
  const played = media.filter((track) => track.playback === 'automatic'),
    begins = element('p:cond', { evt: 'onBegin', delay: 0 }, [element('p:tn', { val: 2 })]),
    sequence = numbered(
      element('p:seq', { concurrent: 1, nextAc: 'seek' }, [
        element('p:cTn', { dur: 'indefinite', nodeType: 'mainSeq' }, [
          element('p:childTnLst', {}, [holding({}, waiting('indefinite', begins), inOrder(steps, played))]),
        ]),
        turn('prev', 'onPrev'),
        turn('next', 'onNext'),
      ]),
      2,
    ),
    after = 2 + [...everyElement(sequence)].filter((one) => one.name === 'p:cTn').length
  const root = element('p:cTn', { id: 1, dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' }, [
    element('p:childTnLst', {}, [
      ...(steps.length === 0 && played.length === 0 ? [] : [sequence]),
      ...paths.map((path, i) => interactive(path, after + 2 * i)),
      ...media.map((track, i) => mediaNode(track, after + 2 * paths.length + i)),
    ]),
  ])
  return element('p:timing', {}, [element('p:tnLst', {}, [element('p:par', {}, [root])])])
}
const signature = (tree: Element): string =>
  writeXml(
    mapElements(tree, ({ name, attributes, children }) =>
      element(
        name,
        Object.fromEntries(
          Object.entries(attributes)
            .filter(([key]) => name !== 'p:cTn' || key !== 'id')
            .sort(([one], [other]) => (one < other ? -1 : 1)),
        ),
        children,
      ),
    ),
    false,
  )

export const buildsOn = (tree: Element | undefined) => timelineOn(tree)?.steps
export function timelineOn(
  tree: Element | undefined,
):
  | { readonly steps: readonly Build[]; readonly paths: readonly MotionPath[]; readonly media: readonly MediaTiming[] }
  | undefined {
  const timing = tree === undefined ? undefined : timingOf(tree)
  if (timing === undefined) return { steps: [], paths: [], media: [] }
  const root = at(timing, 'p:tnLst', 'p:par', 'p:cTn', 'p:childTnLst')
  if (root === undefined) return undefined
  const sequences = elementsOf(root)
  const main = sequences.find((s) => child(s, 'p:cTn')?.attributes['nodeType'] === 'mainSeq')
  const list = at(main, 'p:cTn', 'p:childTnLst', 'p:par', 'p:cTn', 'p:childTnLst')
  const targets = new Map(shapesOn(tree).map((shape) => [numberOfShape(shape.element), shape.id]))
  const lengths = lengthsOfPlayed(list),
    paths: MotionPath[] = [],
    media: MediaTiming[] = []
  for (const sequence of sequences) {
    if (sequence === main) continue
    if (sequence.name === 'p:audio' || sequence.name === 'p:video') {
      const track = timingFromMedia(sequence, lengths)
      if (track === undefined || !targets.has(track.number) || media.some((t) => t.number === track.number))
        return undefined
      media.push(track)
      continue
    }
    const path = pathFrom(sequence, targets)
    if (path === undefined || paths.length >= 256 || paths.some((p) => p.id === path.id)) return undefined
    paths.push(path)
  }
  const steps: Build[] = []
  let time = 0
  for (const effectPar of effectsIn(list)) {
    const group = child(effectPar, 'p:cTn'),
      condition = at(group, 'p:stCondLst', 'p:cond'),
      children = child(group, 'p:childTnLst')
    if (child(children, 'p:cmd') !== undefined) continue
    const effect = child(children, 'p:animEffect') ?? child(children, 'p:animScale')
    const behavior = child(effect, 'p:cBhvr'),
      duration = child(behavior, 'p:cTn')?.attributes['dur']
    const number = at(behavior, 'p:tgtEl', 'p:spTgt')?.attributes['spid']
    if (number === undefined) return undefined
    const id = targets.get(number)
    const phase =
      effect?.name === 'p:animScale' ? 'emphasis' : effect?.attributes['transition'] === 'in' ? 'entrance' : 'exit'
    const durationMs = Number(duration) * (phase === 'emphasis' ? 2 : 1),
      delayMs = Number(condition?.attributes['delay']) - (lengths.size === 0 ? 0 : time)
    if (
      id === undefined ||
      !Number.isSafeInteger(delayMs) ||
      delayMs < 0 ||
      !Number.isSafeInteger(durationMs) ||
      durationMs < 1 ||
      !Number.isSafeInteger(time + delayMs + durationMs)
    )
      return undefined
    steps.push({ id, number, phase, delayMs, durationMs, startMs: time + delayMs, order: steps.length + 1 })
    time += delayMs + durationMs
  }
  const expected = buildTree(steps, paths, media)
  return expected !== undefined && signature(timing) === signature(expected) ? { steps, paths, media } : undefined
}
export function buildsWithout(tree: Element | undefined, gone: ReadonlySet<string>): Element | undefined {
  const timeline = timelineOn(tree),
    stays = (one: { readonly number: string }): boolean => !gone.has(one.number)
  return timeline === undefined
    ? undefined
    : buildTree(
        timeline.steps.filter(stays),
        timeline.paths.filter((path) => stays(path) && !gone.has(path.triggerNumber)),
        timeline.media.filter(stays),
      )
}
export function motionAt(steps: readonly Build[], targets: readonly string[], atMs: number): Motion {
  let opacity = 1,
    scale = 1
  for (const id of targets) {
    const own = steps.filter((s) => s.id === id)
    let visible = own.find((s) => s.phase !== 'emphasis')?.phase === 'entrance' ? 0 : 1
    for (const s of own) {
      if (s.startMs > atMs) break
      const fraction = Math.min(1, (atMs - s.startMs) / s.durationMs)
      if (s.phase === 'emphasis') scale *= 1 + 0.15 * (1 - Math.abs(2 * fraction - 1))
      else visible = s.phase === 'entrance' ? fraction : 1 - fraction
    }
    opacity *= visible
  }
  return { atMs, opacity, scale }
}
export function buildInfo(
  deck: DeckReader,
  slide: SlideEntry,
  shape: ShapeView,
  includeMedia: boolean,
  atMs: number | undefined,
): {
  readonly media?: Clip
  readonly builds?: readonly BuildTiming[]
  readonly motion?: Motion
  readonly motionPath?: PathDetail
} {
  const tree = deck.tree(slide.path),
    timeline = timelineOn(tree)
  if (timeline === undefined) return {}
  const { id, groups } = shape,
    media = includeMedia ? mediaTrack(deck, shape.element, timeline.media)?.clip : undefined
  const all = timeline.steps
  const path = timeline.paths.find((p) => p.id === id)
  const trigger = path === undefined ? undefined : shapesOn(tree).find((s) => s.id === path.trigger)
  const builds = all
    .filter((s) => s.id === id)
    .map(({ order, phase, startMs, durationMs, delayMs }) => ({ order, phase, startMs, durationMs, delayMs }))
  const ids = [id, ...groups.flatMap((g) => idOfShape(g) ?? [])]
  return {
    ...(media === undefined ? {} : { media }),
    ...(builds.length === 0 ? {} : { builds }),
    ...(path === undefined || trigger === undefined
      ? {}
      : {
          motionPath: { trigger: shapeAddress(deck, slide, trigger), durationMs: path.durationMs, points: path.points },
        }),
    ...(atMs === undefined
      ? {}
      : {
          motion: {
            ...motionAt(all, ids, atMs),
            ...(path === undefined ? {} : { offset: offsetAt(path, atMs, deck.size) }),
          },
        }),
  }
}
