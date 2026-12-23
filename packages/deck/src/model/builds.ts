import { mediaTrack, type Clip } from './media.ts'
import { mediaNode, timingFromMedia, type MediaTiming } from './media-timing.ts'
import { at, child, element, elementsOf, mapElements, withAttributes, writeXml, type Element } from '@office/ooxml'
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
function activity(step: Target, index: number): Element {
  const pulse = step.phase === 'emphasis',
    entrance = step.phase === 'entrance'
  const clock = element('p:cTn', {
    id: 4 + index * 2,
    dur: pulse ? Math.ceil(step.durationMs / 2) : step.durationMs,
    fill: 'hold',
    autoRev: pulse ? '1' : undefined,
  })
  const behavior = element('p:cBhvr', {}, [clock, element('p:tgtEl', {}, [element('p:spTgt', { spid: step.number })])])
  const effect = pulse
    ? element('p:animScale', {}, [behavior, element('p:to', { x: 115000, y: 115000 })])
    : element('p:animEffect', { transition: entrance ? 'in' : 'out', filter: 'fade' }, [behavior])
  const group = element(
    'p:cTn',
    {
      id: 3 + index * 2,
      presetID: pulse ? '6' : '10',
      presetClass: pulse ? 'emph' : entrance ? 'entr' : 'exit',
      fill: 'hold',
      nodeType: 'afterEffect',
    },
    [element('p:stCondLst', {}, [element('p:cond', { delay: step.delayMs })]), element('p:childTnLst', {}, [effect])],
  )
  return element('p:par', {}, [group])
}
export function buildTree(
  steps: readonly Target[],
  paths: readonly MotionPath[],
  media: readonly MediaTiming[] = [],
): Element | undefined {
  if (steps.length === 0 && paths.length === 0 && media.length === 0) return undefined
  const sequence = element('p:seq', { concurrent: 0, nextAc: 'seek' }, [
    element('p:cTn', { id: 2, dur: 'indefinite', nodeType: 'mainSeq' }, [
      element('p:childTnLst', {}, steps.map(activity)),
    ]),
  ])
  const root = element('p:cTn', { id: 1, dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' }, [
    element('p:childTnLst', {}, [
      ...(steps.length === 0 ? [] : [sequence]),
      ...paths.map((p, i) => interactive(p, 3 + 2 * (steps.length + i))),
      ...media.map((track, i) => mediaNode(track, 3 + 2 * (steps.length + paths.length) + i)),
    ]),
  ])
  return element('p:timing', {}, [element('p:tnLst', {}, [element('p:par', {}, [root])])])
}
const signature = (tree: Element): string =>
  writeXml(
    mapElements(tree, (node) => (node.name === 'p:cTn' ? withAttributes(node, { id: undefined }) : node)),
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
  const list = at(main, 'p:cTn', 'p:childTnLst')
  const targets = new Map(shapesOn(tree).map((shape) => [numberOfShape(shape.element), shape.id]))
  const paths: MotionPath[] = [],
    media: MediaTiming[] = []
  for (const sequence of sequences) {
    if (sequence === main) continue
    if (sequence.name === 'p:audio' || sequence.name === 'p:video') {
      const track = timingFromMedia(sequence)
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
  for (const run of list === undefined ? [] : elementsOf(list)) {
    const group = child(run, 'p:cTn'),
      condition = at(group, 'p:stCondLst', 'p:cond'),
      children = child(group, 'p:childTnLst')
    const effect = child(children, 'p:animEffect') ?? child(children, 'p:animScale')
    const behavior = child(effect, 'p:cBhvr'),
      duration = child(behavior, 'p:cTn')?.attributes['dur']
    const number = at(behavior, 'p:tgtEl', 'p:spTgt')?.attributes['spid']
    if (number === undefined) return undefined
    const id = targets.get(number)
    const phase =
      effect?.name === 'p:animScale' ? 'emphasis' : effect?.attributes['transition'] === 'in' ? 'entrance' : 'exit'
    const durationMs = Number(duration) * (phase === 'emphasis' ? 2 : 1),
      delayMs = Number(condition?.attributes['delay'])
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
