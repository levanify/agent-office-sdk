import { at, child, element, isElement, withChildren, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { masterBox } from './notes.ts'
import { targetIn } from './relations.ts'
import { mapTree, shapeElements, treeRoot } from './shape-tree.ts'
import { bodyText } from './text-body.ts'

export type PrintKind = 'notes' | 'handout'
interface Master { readonly header: string; readonly footer: string; readonly slots?: number }
const header = 'Office print header', footer = 'Office print footer', preview = 'Office handout slide '
const name = (shape: Element): string => at(shape, 'p:nvSpPr', 'p:cNvPr')?.attributes['name'] ?? ''
export const masterPath = (deck: DeckReader, kind: PrintKind): string | undefined =>
  targetIn(at(deck.tree(deck.main), `p:${kind}MasterIdLst`, `p:${kind}MasterId`)) ?? deck.related(deck.main, kind + 'Master')
export function printMaster(deck: DeckReader, kind: PrintKind): Master {
  const path = masterPath(deck, kind), shapes = shapeElements(treeRoot(path === undefined ? undefined : deck.tree(path)))
  const text = (label: string): string => bodyText(child(shapes.find((s) => name(s) === label), 'p:txBody'))
  const slots = shapes.filter((s) => name(s).startsWith(preview)).length
  return { header: text(header), footer: text(footer), ...kind === 'handout' ? { slots: slots === 2 || slots === 6 ? slots : 4 } : {} }
}
export function filledMaster(master: Element, fields: Master): Element {
  return mapTree(master, (root) => {
    const kept = root.children.filter((c) => !isElement(c) || (name(c) !== header && name(c) !== footer && !name(c).startsWith(preview)))
    const extra: Element[] = []
    let id = 1
    for (const item of shapeElements(root)) {
      if (kept.includes(item)) id = Math.max(id, Number(at(item, 'p:nvSpPr', 'p:cNvPr')?.attributes['id'] ?? 0))
    }
    const text = (value: string) => [element('a:p', {}, [element('a:r', {}, [element('a:rPr', { sz: 1000 }), element('a:t', {}, [value])])])]
    if (fields.header !== '') extra.push(masterBox(++id, header, 'hdr', id, [27, 8, 486, 26], text(fields.header)))
    if (fields.footer !== '') extra.push(masterBox(++id, footer, 'ftr', id, [27, 686, 486, 26], text(fields.footer)))
    if (fields.slots !== undefined) {
      const columns = fields.slots === 2 ? 1 : 2, w = 486 / columns, h = 630 / (fields.slots / columns)
      for (let i = 0; i < fields.slots; i++) {
        extra.push(masterBox(++id, preview + (i + 1), 'sldImg', id, [32 + i % columns * w, 50 + Math.floor(i / columns) * h, w - 10, h - 10], undefined))
      }
    }
    const extension = kept.filter((c) => isElement(c) && c.name === 'p:extLst')
    return withChildren(root, [...kept.filter((c) => !extension.includes(c)), ...extra, ...extension])
  })
}
