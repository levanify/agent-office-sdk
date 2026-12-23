import type { RawEdit } from '@office/core'
import { picturesOf } from '../model/address.ts'
import { firstElement } from '../model/tree.ts'
import type { DocView } from './doc-view.ts'

export function editAndChooseChart(view: DocView, edit: RawEdit, says: string): void {
  editAndChoose(view, edit, says)
}
export function addAndSelectPicture(view: DocView, edit: RawEdit, description: string, says = 'Add a picture'): void {
  editAndChoose(view, edit, says, description)
}
function editAndChoose(view: DocView, edit: RawEdit, says: string, description?: string): void {
  const drawings = () =>
    picturesOf(view.doc)
      .filter((p) =>
        description === undefined
          ? p.chart
          : !p.chart && firstElement(p.drawing, 'wp:docPr')?.attributes['descr'] === description,
      )
      .map((p) => ({ block: p.block, address: `${p.block}/d${p.number}` }))
  const before = new Set(drawings().map((c) => c.address))
  if (!view.edit([edit], says)) return
  const select = (): void => {
    const [made, second] = drawings().filter((c) => !before.has(c.address))
    if (made === undefined || second !== undefined) return
    view.chooseNear(made)
    view.reveal({ block: made.block, at: 0 })
    if (view.panel !== 'picture') view.openPanel('picture')
  }
  if (description === undefined || view.host.view().waiting === 0) return select()
  const {
    panel,
    state: { picture },
    over: { to },
  } = view
  const stop = view.lifetime.follow(view.host.subscribe, () => {
    if (view.host.view().waiting > 0) return
    stop()
    if (
      view.panel === panel &&
      view.state.picture === picture &&
      view.over.to.block === to.block &&
      view.over.to.at === to.at
    )
      select()
  })
}
