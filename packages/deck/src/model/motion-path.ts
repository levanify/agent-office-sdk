import { z } from 'zod'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { at, child, element, flagAt, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { aboutShape, numberOfShape } from './shape-tree.ts'
import type { ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { At, shapeAtAddress } from './targets.ts'

const coordinate = z.number().min(-1).max(1)
const route = z.strictObject({
  durationMs: z.int().min(2).max(60_000),
  points: z
    .array(z.strictObject({ x: coordinate, y: coordinate }))
    .min(1)
    .max(64),
})
export const PathInput = route.extend({ at: At, trigger: At.describe('Object clicked on this slide') })
export type PathInput = z.infer<typeof PathInput>
export interface Point {
  readonly x: number
  readonly y: number
}
export interface PathDetail {
  readonly trigger: string
  readonly points: readonly Point[]
  readonly durationMs: number
}
export interface MotionPath extends PathDetail {
  readonly id: string
  readonly number: string
  readonly triggerNumber: string
}

const moving = (points: readonly Point[]) => points.some((p) => p.x !== 0 || p.y !== 0)
const visible = (shape: ShapeView) =>
  ![shape.element, ...shape.groups].some((e) => flagAt(aboutShape(e), 'hidden') === true)
export const canTrigger = (shape: ShapeView) =>
  shape.kind !== 'group' &&
  visible(shape) &&
  ![shape.element, ...shape.groups].some((e) => child(aboutShape(e), 'a:hlinkClick') !== undefined)
export function resolvePaths(
  deck: DeckReader,
  slide: SlideEntry,
  inputs: readonly PathInput[],
): readonly MotionPath[] | Refusal<'invalid'> {
  const targets = new Set<string>(),
    paths: MotionPath[] = []
  for (const input of inputs) {
    const from = shapeAtAddress(deck, input.at),
      on = shapeAtAddress(deck, input.trigger)
    if (isRefusal(from)) return from
    if (isRefusal(on)) return on
    for (const place of [from, on]) {
      if (
        place.slide.id !== slide.id ||
        place.found.cell !== undefined ||
        place.found.mark !== undefined ||
        !visible(place.shape) ||
        !/^\d+$/.test(numberOfShape(place.shape.element))
      )
        return refuse('invalid', 'Use whole visible objects on this slide')
    }
    if (!canTrigger(on.shape)) return refuse('invalid', 'Choose a single trigger without a click link')
    if (targets.has(from.shape.id) || !moving(input.points))
      return refuse('invalid', 'Use one nonstationary path per moving object')
    targets.add(from.shape.id)
    paths.push({
      id: from.shape.id,
      number: numberOfShape(from.shape.element),
      trigger: on.shape.id,
      triggerNumber: numberOfShape(on.shape.element),
      points: input.points,
      durationMs: input.durationMs,
    })
  }
  return paths
}
const target = (number: string) => element('p:tgtEl', {}, [element('p:spTgt', { spid: number })])
export function interactive(path: MotionPath, id: number): Element {
  const behavior = element('p:cBhvr', {}, [
    element('p:cTn', { id: id + 1, dur: path.durationMs, fill: 'hold' }),
    target(path.number),
    element(
      'p:attrNameLst',
      {},
      ['ppt_x', 'ppt_y'].map((name) => element('p:attrName', {}, [name])),
    ),
  ])
  const points = path.points.map(({ x, y }) => 'L ' + x + ' ' + y).join(' ')
  const action = element(
    'p:animMotion',
    { origin: 'layout', path: 'M 0 0 ' + points + ' E', pathEditMode: 'relative' },
    [behavior],
  )
  const condition = element('p:cond', { evt: 'onClick', delay: 0 }, [target(path.triggerNumber)])
  return element('p:seq', { concurrent: 1 }, [
    element('p:cTn', { id, restart: 'always', fill: 'hold', nodeType: 'interactiveSeq' }, [
      element('p:stCondLst', {}, [condition]),
      element('p:childTnLst', {}, [action]),
    ]),
  ])
}
export function pathFrom(sequence: Element, targets: ReadonlyMap<string, string>): MotionPath | undefined {
  const node = child(sequence, 'p:cTn'),
    action = at(node, 'p:childTnLst', 'p:animMotion'),
    behavior = child(action, 'p:cBhvr')
  const triggerNumber = at(node, 'p:stCondLst', 'p:cond', 'p:tgtEl', 'p:spTgt')?.attributes['spid']
  const number = at(behavior, 'p:tgtEl', 'p:spTgt')?.attributes['spid']
  if (number === undefined || triggerNumber === undefined) return undefined
  const id = targets.get(number),
    trigger = targets.get(triggerNumber)
  const path = action?.attributes['path']
  if (id === undefined || trigger === undefined || path === undefined || path.length > 4096) return undefined
  const points = path
    .slice(6, -2)
    .split(' L ')
    .map((point) => {
      const [x, y] = point.replace(/^L /, '').split(' ')
      return { x: Number(x), y: Number(y) }
    })
  const read = route.safeParse({ durationMs: Number(child(behavior, 'p:cTn')?.attributes['dur']), points })
  if (!read.success || !moving(read.data.points)) return undefined
  return { id, number, trigger, triggerNumber, ...read.data }
}
export function offsetAt(path: PathDetail, atMs: number, size: DeckReader['size']): Point {
  const start = { x: 0, y: 0 }
  const vertices = [start, ...path.points.map((p) => ({ x: p.x * size.width, y: p.y * size.height }))]
  const segments = vertices.slice(1).map((end, i) => {
    const from = vertices[i] ?? start
    const dx = end.x - from.x,
      dy = end.y - from.y
    return { from, end, length: Math.sqrt(dx * dx + dy * dy) }
  })
  const total = segments.reduce((sum, s) => sum + s.length, 0)
  let distance = (Math.max(0, atMs) * total) / path.durationMs
  for (const { from, end, length } of segments) {
    if (length > 0 && distance < length) {
      const share = distance / length
      return { x: from.x + (end.x - from.x) * share, y: from.y + (end.y - from.y) * share }
    }
    distance -= length
  }
  return vertices.at(-1) ?? start
}
