import type { RawEdit } from '@office/core'
import { picturesOf } from '../model/address.ts'
import type { DocView } from './doc-view.ts'

const chartsIn = ({ doc }: DocView): readonly { readonly block: string; readonly address: string }[] => picturesOf(doc).filter((p) => p.chart).map((p) => ({ block: p.block, address: `${p.block}/d${p.number}` }))
export function editAndChooseChart(view: DocView, edit: RawEdit, says: string): void {
  const before = new Set(chartsIn(view).map((c) => c.address))
  if (!view.edit([edit], says)) return
  const made = chartsIn(view).find((c) => !before.has(c.address))
  if (made === undefined) return
  view.chooseNear(made)
  view.reveal({ block: made.block, at: 0 })
  if (view.panel !== 'picture') view.openPanel('picture')
}
