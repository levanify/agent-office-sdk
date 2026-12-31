import { defineEdit, placeFrom, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import { SetLayer, LayerId, LayerUpdate, following, type LayerState } from '../../model/layers.ts'

export const setLayer: Edit<LayerState, LayerState, 'setLayer', typeof SetLayer.Type, LayerUpdate> = defineEdit<
  LayerState,
  LayerState
>()({
  name: 'setLayer',
  role: 'editor',
  version: 1,
  input: SetLayer,
  stored: LayerUpdate,
  says: 'Choose view visibility, print visibility or a one-based position for an existing PDF layer',
  refuses: ['invalid', 'deleted', 'not_allowed', 'changed_since', 'unsupported'],
  resolve: ({ layerSettings: state }, { revision, id, view, print, order }, context) => {
    if (state === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use the original PDF to edit layers')
    }
    if (revision !== context.baseRevision) return refuse('changed_since', 'Use the revision of the PDF you read')
    if (view === undefined && print === undefined && order === undefined)
      return refuse('invalid', 'Choose a visibility or position')
    const current = state.layers.find((item) => item.id === id)
    if (current === undefined) return refuse('deleted', 'That layer no longer exists')
    if (order !== undefined && order > state.layers.length)
      return refuse('invalid', 'Choose a position within the layer list')
    const before = { view: current.view, print: current.print, next: following(state.layers, current.order) }
    const next =
      order === undefined ? before.next : (state.layers.filter((item) => item.id !== id)[order - 1]?.id ?? null)
    return Schema.decodeUnknownSync(LayerUpdate)({
      id,
      before,
      after: { view: view ?? before.view, print: print ?? before.print, next },
    })
  },
  check: ({ layerSettings: state }, change) => {
    if (state === undefined) return refuse('unsupported', 'This PDF cannot edit layers')
    const { id, before, after } = change
    const layer = state.layers.find((item) => item.id === id)
    if (layer === undefined) return refuse('deleted', 'That layer no longer exists')
    if (layer.locked) return refuse('not_allowed', 'The layer is locked')
    if (after.next === id || (after.next !== null && !state.layers.some((item) => item.id === after.next)))
      return refuse('invalid', 'Choose an existing adjacent layer')
    if (
      layer.view !== before.view ||
      layer.print !== before.print ||
      following(state.layers, layer.order) !== before.next
    )
      return refuse('changed_since', 'The layer changed')
    return state.supports?.(change) === false
      ? refuse('unsupported', 'This PDF cannot safely save its layer choices')
      : undefined
  },
  touches: (_state, { id }) => [
    { writes: placeOf(id), what: 'content' },
    { writes: placeFrom('pdfLayerConfiguration'), what: 'content' },
  ],
  apply: (state, change) => {
    const { id, before, after } = change
    state.layerSettings?.apply(change)
    return undoWith(setLayer, { id, before: after, after: before })
  },
  example: { revision: 0, id: Schema.decodeUnknownSync(LayerId)('g_5g0R'), view: true, print: false },
})
