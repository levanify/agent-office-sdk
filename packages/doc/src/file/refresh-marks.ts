import { elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { fieldName } from '../model/inline.ts'
import { isOn } from '../model/tree.ts'

interface Field {
  readonly start: Element
  readonly inList: boolean
  code: string
}
const pages: ReadonlySet<string> = new Set(['PAGE', 'PAGEREF', 'NUMPAGES', 'SECTIONPAGES']),
  lists: ReadonlySet<string> = new Set(['TOC', 'TOA', 'INDEX'])
const nameOf = (one: Field): string => fieldName(one.code.trim())

function fieldsIn(tree: Element): readonly Field[] {
  const all: Field[] = [],
    open: Field[] = []
  const begin = (start: Element, code: string): Field => {
    const one = { start, code, inList: open.some((outer) => lists.has(nameOf(outer))) }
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
        const last = open.at(-1)
        if (last !== undefined) last.code += one.children.filter((part) => typeof part === 'string').join('')
      } else walk(one)
    }
  }
  walk(tree)
  return all
}
export function withoutEarlyRefresh(tree: Element): Element {
  const fields = fieldsIn(tree)
  if (!fields.some((one) => pages.has(nameOf(one)) && !one.inList)) return tree
  const calm = new Set(
    fields
      .filter(
        (one) => (pages.has(nameOf(one)) || lists.has(nameOf(one))) && isOn(one.start.attributes['w:dirty'] ?? '0'),
      )
      .map((one) => one.start),
  )
  const walk = (parent: Element): Element => {
    const now = calm.has(parent) ? withAttributes(parent, { 'w:dirty': undefined }) : parent,
      children = now.children.map((one) => (typeof one === 'string' ? one : walk(one)))
    return children.every((one, i) => one === now.children[i]) ? now : withChildren(now, children)
  }
  return calm.size === 0 ? tree : walk(tree)
}
