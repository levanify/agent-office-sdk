import { defineEdit, refuse, isRefusal, undoWith, type Edit, ownData } from '@office/core'
import {
  arrangementReasons,
  arrangeTouches,
  pageProblem,
  identify,
  stale,
  type ArrangementState,
} from '../../model/page-arrangement.ts'
import type { FurnitureState } from '../../model/page-furniture.ts'
import { StampUpdate, WatermarkInput } from '../../model/watermark.ts'
const readStampUpdate = ownData(StampUpdate)
type State = FurnitureState & ArrangementState
export const watermark: Edit<State, State, 'watermark', typeof WatermarkInput.Type, StampUpdate> = defineEdit<
  State,
  State
>()({
  name: 'watermark',
  role: 'editor',
  version: 1,
  input: WatermarkInput,
  stored: StampUpdate,
  says: 'Set or remove a background or foreground PDF watermark',
  refuses: arrangementReasons,
  example: { pages: 'all', layer: 'background', asset: { text: 'DRAFT' }, opacity: 0.2 },
  resolve: (state, input, context) => {
    const available = identify(state, context)
    if (isRefusal(available)) return available
    if (state.furniture === undefined) return refuse('unsupported', 'Use an editable source PDF')
    const { layer, pages, asset } = input
    if (asset === null && pages !== 'all') return refuse('invalid', 'Remove a whole watermark layer using all pages')
    if (pages !== 'all' && new Set(pages).size !== pages.length) return refuse('invalid', 'Choose each page once')
    if (asset !== null && 'text' in asset && asset.text.trim() === '')
      return refuse('invalid', 'Use visible text for the watermark')
    const before = state.furniture.watermarks.find((item) => item.layer === layer) ?? null
    return readStampUpdate({ layer, before, after: asset === null ? null : input })
  },
  check: ({ furniture }, change) => {
    if (furniture === undefined) return refuse('unsupported', 'Use an editable source PDF')
    const current = furniture.watermarks.find((item) => item.layer === change.layer) ?? null
    if (JSON.stringify(change.before) !== JSON.stringify(current)) return stale()
    if (change.after !== null && change.after.layer !== change.layer)
      return refuse('invalid', 'Use one layer per change')
    return pageProblem(furniture.check(change))
  },
  touches: arrangeTouches,
  apply: ({ furniture }, change) => {
    furniture?.apply(change)
    return undoWith(watermark, { layer: change.layer, before: change.after, after: change.before })
  },
})
