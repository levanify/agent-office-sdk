import { Result, Schema } from 'effect'
import { readAs } from '@office/core'
import { at, child, element, elementsOf, isElement, withChildren, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { placeholderType } from './inherit.ts'
import { masterBox } from './notes.ts'
import { targetIn } from './relations.ts'
import { placeholderOf } from './shapes.ts'
import { slidesOnHandout } from './slide-show.ts'
import { mapTree, shapeElements, treeRoot } from './shape-tree.ts'
import { bodyText, bodyWith, paragraphsOf } from './text-body.ts'

export type PrintKind = 'notes' | 'handout'
export const handoutSlots = Schema.Literals([2, 3, 4, 6, 9])
export type HandoutSlots = typeof handoutSlots.Type
interface HandoutGrid {
  readonly columns: number
  readonly rows: number
  readonly lined?: true
}
export const handoutGrids: Readonly<Record<HandoutSlots, HandoutGrid>> = {
  2: { columns: 1, rows: 2 },
  3: { columns: 2, rows: 3, lined: true },
  4: { columns: 2, rows: 2 },
  6: { columns: 2, rows: 3 },
  9: { columns: 3, rows: 3 },
}
export function handoutCell({ columns, lined }: HandoutGrid, slot: number): readonly [column: number, row: number] {
  return lined === true ? [0, slot] : [slot % columns, Math.floor(slot / columns)]
}
interface Written {
  readonly header: string
  readonly footer: string
}
export interface PrintFields extends Written {
  readonly slots?: HandoutSlots
  readonly date?: string
}
type Place = readonly [number, number, number, number]
interface Field {
  readonly type: 'hdr' | 'ftr'
  readonly name: string
  readonly place: Place
}
const header: Readonly<Field> = { type: 'hdr', name: 'Office print header', place: [27, 8, 486, 26] },
  footer: Readonly<Field> = { type: 'ftr', name: 'Office print footer', place: [27, 686, 486, 26] },
  preview = 'Office handout slide '
const name = (shape: Element): string => at(shape, 'p:nvSpPr', 'p:cNvPr')?.attributes['name'] ?? ''
const isPreview = (shape: Element): boolean => name(shape).startsWith(preview)
const isOwn = (shape: Element): boolean =>
  name(shape) === header.name || name(shape) === footer.name || isPreview(shape)
export const withoutPreviews = (master: Element): Element =>
  shapeElements(treeRoot(master)).some(isPreview)
    ? mapTree(master, (root) =>
        withChildren(
          root,
          root.children.filter((c) => !isElement(c) || !isPreview(c)),
        ),
      )
    : master
const holds = (shape: Element, type: string): boolean => {
  const ph = placeholderOf(shape)
  return ph !== undefined && placeholderType(ph) === type && child(shape, 'p:txBody') !== undefined
}
const filledByOffice = (body: Element | undefined): boolean =>
  paragraphsOf(body).some((p) =>
    elementsOf(p).some((run) => run.name === 'a:fld' && run.attributes['type']?.startsWith('datetime') === true),
  )

export const masterPath = (deck: DeckReader, kind: PrintKind): string | undefined =>
  targetIn(at(deck.tree(deck.main), `p:${kind}MasterIdLst`, `p:${kind}MasterId`)) ??
  deck.related(deck.main, kind + 'Master')
function fieldsOn(tree: Element | undefined): PrintFields {
  const shapes = shapeElements(treeRoot(tree))
  const text = (type: string): string => {
    const all = shapes.filter((s) => holds(s, type)),
      body = child(all.find(isOwn) ?? all[0], 'p:txBody')
    return filledByOffice(body) ? '' : bodyText(body)
  }
  const date = text('dt')
  return { header: text('hdr'), footer: text('ftr'), ...(date === '' ? {} : { date }) }
}
export function printMaster(deck: DeckReader, kind: PrintKind): PrintFields {
  const path = masterPath(deck, kind),
    tree = path === undefined ? undefined : deck.tree(path),
    slots = slidesOnHandout(deck) ?? shapeElements(treeRoot(tree)).filter(isPreview).length
  return {
    ...fieldsOn(tree),
    ...(kind === 'handout' ? { slots: Result.getOrUndefined(readAs(handoutSlots, slots)) ?? 4 } : {}),
  }
}
export function notesFields(deck: DeckReader, slidePath: string, master: PrintFields): PrintFields {
  const path = deck.related(slidePath, 'notesSlide'),
    own = fieldsOn(path === undefined ? undefined : deck.tree(path))
  return {
    ...master,
    ...own,
    header: own.header === '' ? master.header : own.header,
    footer: own.footer === '' ? master.footer : own.footer,
  }
}
export function filledMaster(master: Element, fields: Written): Element {
  return mapTree(master, (root) => {
    const kept = root.children.filter((c) => !isElement(c) || !isOwn(c)),
      shapes = kept.filter(isElement),
      extra: Element[] = [],
      changed = new Map<Element, Element>()
    let id = 1
    for (const item of shapes) id = Math.max(id, Number(at(item, 'p:nvSpPr', 'p:cNvPr')?.attributes['id'] ?? 0))
    const write = (field: Field, value: string): void => {
      const there = shapes.find((s) => holds(s, field.type))
      if (there !== undefined) changed.set(there, withWords(there, value))
      else if (value !== '')
        extra.push(
          masterBox(++id, field.name, field.type, id, field.place, [
            element('a:p', {}, [element('a:r', {}, [element('a:rPr', { sz: 1000 }), element('a:t', {}, [value])])]),
          ]),
        )
    }
    write(header, fields.header)
    write(footer, fields.footer)
    const isExtension = (c: Element | string): boolean => isElement(c) && c.name === 'p:extLst'
    return withChildren(root, [
      ...kept.filter((c) => !isExtension(c)).map((c) => (isElement(c) ? (changed.get(c) ?? c) : c)),
      ...extra,
      ...kept.filter(isExtension),
    ])
  })
}
const withWords = (shape: Element, value: string): Element =>
  withChildren(
    shape,
    shape.children.map((c) =>
      isElement(c) && c.name === 'p:txBody' && bodyText(c) !== value ? bodyWith(c, value) : c,
    ),
  )
