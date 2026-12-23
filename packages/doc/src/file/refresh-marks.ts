import { elementsOf, everyElement, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { fieldSeats, saidBy } from '../model/field-results.ts'
import { fieldName } from '../model/inline.ts'
import { isOn } from '../model/tree.ts'

export const pagesNote =
    'Page numbers show ? until Word updates the fields, because this copy was made without a page layout',
  pagesInTextNote = 'Page numbers show ? because this copy was made without a page layout'
class Field {
  readonly start: Element
  readonly inList: boolean
  #code: string
  constructor(start: Element, inList: boolean, code: string) {
    this.start = start
    this.inList = inList
    this.#code = code
  }
  extend(code: string): void {
    this.#code += code
  }
  get name(): string {
    return fieldName(this.#code.trim())
  }
}
const pages: ReadonlySet<string> = new Set(['PAGE', 'PAGEREF', 'NUMPAGES', 'SECTIONPAGES']),
  lists: ReadonlySet<string> = new Set(['TOC', 'TOA', 'INDEX'])
const asks = (one: Field): boolean => isOn(one.start.attributes['w:dirty'] ?? '0')

function fieldsIn(tree: Element): readonly Field[] {
  const all: Field[] = [],
    open: Field[] = []
  const begin = (start: Element, code: string): Field => {
    const one = new Field(
      start,
      open.some((outer) => lists.has(outer.name)),
      code,
    )
    all.push(one)
    return one
  }
  const walk = (parent: Element): void => {
    for (const one of elementsOf(parent)) {
      if (one.name === 'w:fldSimple') {
        open.push(begin(one, one.attributes['w:instr'] ?? ''))
        walk(one)
        open.pop()
      } else if (one.name === 'w:fldChar') {
        const kind = one.attributes['w:fldCharType']
        if (kind === 'begin') open.push(begin(one, ''))
        if (kind === 'end') open.pop()
      } else if (one.name === 'w:instrText') {
        open.at(-1)?.extend(textOf(one))
      } else walk(one)
    }
  }
  walk(tree)
  return all
}
export function withoutEarlyRefresh(tree: Element): Element {
  const fields = fieldsIn(tree)
  if (!fields.some((one) => pages.has(one.name) && !one.inList)) return tree
  const calm = new Set(
    fields.filter((one) => (pages.has(one.name) || lists.has(one.name)) && asks(one)).map((one) => one.start),
  )
  const walk = (parent: Element): Element => {
    const now = calm.has(parent) ? withAttributes(parent, { 'w:dirty': undefined }) : parent,
      children = now.children.map((one) => (typeof one === 'string' ? one : walk(one)))
    return children.every((one, i) => one === now.children[i]) ? now : withChildren(now, children)
  }
  return calm.size === 0 ? tree : walk(tree)
}
export const refersToUnknownPage = (p: Element): boolean =>
  fieldSeats(p).some((field) => fieldName(field.code) === 'PAGEREF' && saidBy(field).trim() === '?')
export const hasUnknownPages = (tree: Element): boolean =>
  !fieldsIn(tree).some(asks) && [...everyElement(tree)].some((p) => p.name === 'w:p' && refersToUnknownPage(p))
