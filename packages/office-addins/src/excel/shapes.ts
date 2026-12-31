import { Effect } from 'effect'
import { type Asked } from '../model/host-call.ts'
import { refuse } from '@office/core'
import type { Plot } from '../model/advanced.ts'
import type { Bounds, Model, Placement } from '../model/projection.ts'

interface GroupCollection {
  readonly load: (fields: string) => void
  readonly items: readonly { readonly id: string; readonly type: string }[]
}

interface Shape extends Bounds {
  readonly group?: { readonly shapes: GroupCollection } | undefined
  readonly id: string
  readonly visible?: boolean
  readonly type: string
  readonly name: string
  readonly load: (fields: string) => void
  readonly set: (data: (Bounds & { readonly name?: string }) | { readonly visible: boolean }) => void
  readonly fill: { readonly setSolidColor: (color: string) => void }
  readonly delete: () => void
}
export interface Shapes {
  readonly addImage: (source: string) => Shape
  readonly addGeometricShape: (type: 'Rectangle' | 'Diamond') => Shape
  readonly addGroup: (shapes: readonly Shape[]) => Shape
  readonly getItemOrNullObject: (key: string) => Shape & { readonly isNullObject: boolean }
}

const nameOf = (model: Placement['model'], id: string) => 'AgentOffice.' + model.chart + '.' + model.request + '.' + id
export const properties = 'id,name,type,left,top,width,height,visible'

export function matches(shape: Shape, saved: Placement, sync: () => Asked<unknown>) {
  return Effect.gen(function* () {
    const { object, model } = saved
    const equal = (a: number, b: number) => Math.abs(a - b) < 0.01
    const same =
      shape.id === object &&
      shape.name === nameOf(model, object) &&
      shape.type === (model.strategy === 'group' ? 'Group' : 'Image') &&
      equal(shape.left, model.bounds.left) &&
      equal(shape.top, model.bounds.top) &&
      equal(shape.width, model.bounds.width) &&
      equal(shape.height, model.bounds.height)
    if (!same) return false
    if (model.strategy === 'image') return saved.members === undefined
    const children = shape.group?.shapes
    if (!children) return !saved.members
    if (!saved.members) return false
    children.load('id,type')
    yield* sync()
    const remaining = new Set(saved.members)
    if (remaining.has(object)) return false
    for (const child of children.items) {
      if (child.type !== 'GeometricShape' || !remaining.delete(child.id)) return false
    }
    return remaining.size === 0
  })
}

export function stage(shapes: Shapes, model: Model, plot: Plot, png: string) {
  if (model.strategy === 'image') return { shape: shapes.addImage(png), members: undefined }
  const { left, top, width, height } = model.bounds
  const marks = plot.marks.filter((mark) => mark.milestone === true || (mark.height > 0 && mark.width > 0))
  if (marks.length < 2) return refuse('unsupported', 'Choose an image for a plot with fewer than two visible marks.')
  const members = marks.map((mark) => {
    const shape = shapes.addGeometricShape(mark.milestone ? 'Diamond' : 'Rectangle')
    const size = Math.min(8, height * mark.height)
    shape.set({
      left: left + width * mark.left - (mark.milestone ? size / 2 : 0),
      top: top + height * mark.top + (mark.milestone ? (height * mark.height - size) / 2 : 0),
      width: mark.milestone ? size : width * mark.width,
      height: mark.milestone ? size : height * mark.height,
    })
    shape.load('id')
    shape.fill.setSolidColor(mark.value < 0 ? '#B24A39' : mark.series % 2 !== 0 ? '#547AC4' : '#116347')
    return shape
  })
  return { shape: shapes.addGroup(members), members }
}

export function place(shape: Shape, model: Model) {
  shape.set({ ...model.bounds, name: nameOf(model, shape.id) })
  shape.load(properties)
}
