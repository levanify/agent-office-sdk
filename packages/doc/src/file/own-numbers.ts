import { everyElement, withChildren, type Element } from '@office/ooxml'

const changes: ReadonlySet<string> = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:rPrChange', 'w:pPrChange', 'w:sectPrChange', 'w:tblPrChange', 'w:tblPrExChange', 'w:trPrChange', 'w:tcPrChange', 'w:tblGridChange', 'w:cellIns', 'w:cellDel', 'w:cellMerge'])

export function withOwnNumbers(tree: Element): Element {
  const seen = new Set<string>()
  let last = 0, twice = false
  for (const e of everyElement(tree)) {
    const id = e.attributes['w:id']
    if (id === undefined || e.name === 'w:id') continue
    if (/^\d+$/.test(id)) last = Math.max(last, Number(id))
    if (!changes.has(e.name)) continue
    if (seen.has(id)) twice = true
    seen.add(id)
  }
  if (!twice) return tree
  const used = new Set<string>()
  const put = (e: Element): Element => {
    const id = changes.has(e.name) ? e.attributes['w:id'] : undefined, next = id !== undefined && used.has(id) ? String(++last) : undefined
    if (id !== undefined) used.add(id)
    const children = e.children.map((c) => (typeof c === 'string' ? c : put(c))), same = children.every((c, i) => c === e.children[i])
    return next === undefined ? (same ? e : withChildren(e, children)) : { name: e.name, attributes: { ...e.attributes, 'w:id': next }, children }
  }
  return put(tree)
}
