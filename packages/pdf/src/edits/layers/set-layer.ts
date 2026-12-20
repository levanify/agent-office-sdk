import { defineEdit, placeFrom, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { LayerChange, LayerId, LayerUpdate, following, type LayerReader, type LayerWriter } from '../../model/layers.ts'

export const setLayer: Edit<LayerReader, LayerWriter, 'setLayer', z.infer<typeof LayerChange>, LayerUpdate> = defineEdit<LayerReader, LayerWriter>()({
  name: 'setLayer', role: 'editor', version: 1, input: LayerChange, stored: LayerUpdate,
  says: 'Choose view visibility, print visibility or a one-based position for an existing PDF layer',
  refuses: ['invalid', 'deleted', 'not_allowed', 'changed_since'],
  resolve: (state, { id, view, print, order }) => {
    if (view === undefined && print === undefined && order === undefined) return refuse('invalid', 'Choose a visibility or position')
    const current = state.layers.find((item) => item.id === id)
    if (current === undefined) return refuse('deleted', 'That layer no longer exists')
    if (order !== undefined && order > state.layers.length) return refuse('invalid', 'Choose a position within the layer list')
    const before = { view: current.view, print: current.print, next: following(state.layers, current.order) }
    const next = order === undefined ? before.next : state.layers.filter((item) => item.id !== id)[order - 1]?.id ?? null
    return LayerUpdate.parse({ id, before, after: { view: view ?? before.view, print: print ?? before.print, next } })
  },
  check: (state, { id, before, after }) => {
    const layer = state.layers.find((item) => item.id === id)
    if (layer === undefined) return refuse('deleted', 'That layer no longer exists')
    if (layer.locked) return refuse('not_allowed', 'The layer is locked')
    if (after.next === id || (after.next !== null && !state.layers.some((item) => item.id === after.next))) return refuse('invalid', 'Choose an existing adjacent layer')
    return layer.view === before.view && layer.print === before.print && following(state.layers, layer.order) === before.next ? undefined : refuse('changed_since', 'The layer changed')
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }, { writes: placeFrom('pdfLayerConfiguration'), what: 'content' }],
  apply: (state, { id, before, after }) => {
    state.changeLayer({ id, before, after })
    return undoWith(setLayer, { id, before: after, after: before })
  },
  example: { id: LayerId.parse('g_5g0R'), view: true, print: false },
})
