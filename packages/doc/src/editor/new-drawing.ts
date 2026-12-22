import type { RawEdit } from '@office/core'
import { picturesOf } from '../model/address.ts'
import type { DocView } from './doc-view.ts'

const drawingsIn = (
  { doc }: DocView,
  chart: boolean,
): readonly { readonly block: string; readonly address: string }[] =>
  picturesOf(doc)
    .filter((p) => p.chart === chart)
    .map((p) => ({ block: p.block, address: `${p.block}/d${p.number}` }))
export function editAndChooseChart(view: DocView, edit: RawEdit, says: string): void {
  editAndChoose(view, edit, says, true)
}
export function addAndSelectPicture(view: DocView, edit: RawEdit): void {
  editAndChoose(view, edit, 'Add a picture', false)
}
function editAndChoose(view: DocView, edit: RawEdit, says: string, chart: boolean): void {
  const before = new Set(drawingsIn(view, chart).map((c) => c.address))
  if (!view.edit([edit], says)) return
  const made = drawingsIn(view, chart).find((c) => !before.has(c.address))
  if (made === undefined) return
  view.chooseNear(made)
  view.reveal({ block: made.block, at: 0 })
  if (view.panel !== 'picture') view.openPanel('picture')
}
