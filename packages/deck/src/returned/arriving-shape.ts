import { Schema } from 'effect'
import { UserText } from '@office/core'
import { LinkId } from '@office/draw'
import { isElement, withChildren, type Element } from '@office/ooxml'
import type { DeckChange } from '../model/changes.ts'
import { withItsNames, ownId } from '../model/names.ts'
import { isShape } from '../model/shape-tree.ts'
import { columnIds, rowIds, tableIn, changeTable } from '../model/table-ids.ts'
import { mapCells } from '../model/table-cells.ts'
import { newName } from '../model/targets.ts'
import { withArrivedMarks } from './arrived-marks.ts'
import { wordsOfShape } from './seen-slide.ts'
import { shapesOn } from '../model/shapes.ts'
import type { Upload } from './taken-shape.ts'
const readLinkId = Schema.decodeUnknownSync(LinkId),
  readUserText = Schema.decodeUnknownSync(UserText)

export interface Arrived {
  readonly shape: Element
  readonly changes: readonly DeckChange[]
}
export function arrivingShape(upload: Upload, slide: string, shape: Element, root: Element): Arrived {
  const marked = (e: Element): Element => {
    const at = `${slide}/${e.attributes[ownId] ?? ''}`,
      table = tableIn(e)
    if (e.name === 'p:grpSp')
      return withChildren(
        e,
        e.children.map((c) => (isElement(c) && isShape(c) ? marked(c) : c)),
      )
    if (table === undefined) return withArrivedMarks(e, upload.marks.at(at).arrives)
    const rows = rowIds(table),
      columns = columnIds(table)
    return changeTable(e, (t) =>
      mapCells(t, (cell, r, c) =>
        withArrivedMarks(cell, upload.marks.at(`${at}/${rows[r] ?? ''}/${columns[c] ?? ''}`).arrives),
      ),
    )
  }
  const named = withItsNames(marked(shape), root),
    brought = upload.parts.bring(named, true)
  return {
    shape: brought.tree,
    changes: [...brought.changes, ...upload.marks.taken(), ...linkedCharts(upload, slide, named)],
  }
}
function linkedCharts({ taking, gave, parts }: Upload, slide: string, shape: Element): readonly DeckChange[] {
  const linked = taking.mine.margin.links.filter((l) => l.kind === 'embeds')
  if (linked.length === 0) return []
  const holder: Element = {
      name: 'p:sld',
      attributes: {},
      children: [
        { name: 'p:cSld', attributes: {}, children: [{ name: 'p:spTree', attributes: {}, children: [shape] }] },
      ],
    },
    says = new Map<string, (typeof linked)[number]>()
  for (const [i, entry] of gave.slides.entries())
    for (const view of shapesOn(gave.tree(entry.path)))
      if (view.kind === 'chart') {
        const at = taking.mine.slides[i],
          link =
            at === undefined
              ? undefined
              : linked.find(
                  (l) =>
                    l.at.startsWith(`${at.id}/`) && taking.mine.addressOf(l.at)?.endsWith(`/${view.name}`) === true,
                )
        if (link !== undefined)
          says.set(
            wordsOfShape(view, (t) => t, gave.tree),
            link,
          )
      }
  return shapesOn(holder).flatMap((view): readonly DeckChange[] => {
    const like = view.kind === 'chart' ? says.get(wordsOfShape(view, parts.markOf, parts.treeOf)) : undefined,
      id = readLinkId(`l_${newName(taking.context)}`)
    return like === undefined
      ? []
      : [{ kind: 'link', id, link: { ...like, id, at: readUserText(`${slide}/${view.id}`) } }]
  })
}
