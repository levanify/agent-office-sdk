import { taking, lastingId, record } from '@office/core'
import { Schema } from 'effect'

export const LayerId = lastingId('PdfLayer', 'g_')
export type LayerId = typeof LayerId.Type
const order = Schema.Int.check(Schema.isGreaterThan(0))
const settings = taking({
  id: LayerId,
  view: Schema.optional(Schema.Boolean),
  print: Schema.optional(Schema.Boolean),
  order: Schema.optional(order),
})
export const SetLayer = record({ ...settings.fields, revision: Schema.Natural })
export type SetLayer = typeof SetLayer.Encoded
export interface Layer {
  readonly id: LayerId
  readonly name: string
  readonly locked: boolean
  readonly view: boolean
  readonly print: boolean
  readonly order: number
}
const choice = record({ view: Schema.Boolean, print: Schema.Boolean, next: Schema.NullOr(LayerId) })
export const LayerUpdate = record({ id: LayerId, before: choice, after: choice })
export type LayerUpdate = typeof LayerUpdate.Type
export interface LayerState {
  readonly layerSettings?: {
    readonly layers: readonly Layer[]
    readonly supports?: (update: LayerUpdate) => boolean
    readonly apply: (update: LayerUpdate) => void
  }
}

export function matches(layer: Layer, other: Pick<Layer, 'view' | 'print' | 'order'>): boolean {
  return layer.view === other.view && layer.print === other.print && layer.order === other.order
}

export function following(layers: readonly Layer[], order: number): LayerId | null {
  return layers[order]?.id ?? null
}

export function updated(layers: readonly Layer[], { id, after }: LayerUpdate): readonly Layer[] {
  const next = [...layers],
    [item] = next.splice(
      layers.findIndex((layer) => layer.id === id),
      1,
    )
  if (item === undefined) throw new Error('Missing checked PDF layer')
  const at = after.next === null ? next.length : next.findIndex((layer) => layer.id === after.next)
  next.splice(at, 0, { ...item, view: after.view, print: after.print })
  return next.map((layer, i) => (layer.order === i + 1 ? layer : { ...layer, order: i + 1 }))
}
