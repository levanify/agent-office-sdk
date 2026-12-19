import { withChildren, type Element } from '@office/ooxml'

const owners: ReadonlyMap<string, readonly [string, string]> = new Map<string, readonly [string, string]>([
  ['w:abstractNum', ['abstract', 'w:abstractNumId']], ['w:abstractNumId', ['abstract', 'w:val']], ['w:num', ['list', 'w:numId']], ['w:numId', ['list', 'w:val']],
  ['w:footnote', ['footnote', 'w:id']], ['w:footnoteReference', ['footnote', 'w:id']], ['w:endnote', ['endnote', 'w:id']], ['w:endnoteReference', ['endnote', 'w:id']],
  ['w:bookmarkStart', ['bookmark', 'w:id']], ['w:bookmarkEnd', ['bookmark', 'w:id']], ['wp:docPr', ['drawing', 'id']], ['pic:cNvPr', ['picture', 'id']], ['w:id', ['control', 'w:val']],
  ['w:commentRangeStart', ['comment', 'w:id']], ['w:commentRangeEnd', ['comment', 'w:id']], ['w:commentReference', ['comment', 'w:id']], ['w:comment', ['comment', 'w:id']],
  ['w:ins', ['change', 'w:id']], ['w:del', ['change', 'w:id']], ['w:rPrChange', ['change', 'w:id']],
])
const whole = /^-?\d+$/

export function withWholeNumbers(trees: ReadonlyMap<string, Element>): ReadonlyMap<string, Element> {
  const most = new Map<string, number>(), asked = new Map<string, Set<string>>()
  const look = (e: Element): void => {
    const owner = owners.get(e.name), value = owner === undefined ? undefined : e.attributes[owner[1]]
    if (owner !== undefined && value !== undefined) {
      const [kind] = owner
      if (whole.test(value)) most.set(kind, Math.max(most.get(kind) ?? 0, Math.min(Number(value), 2_000_000_000)))
      else asked.set(kind, (asked.get(kind) ?? new Set<string>()).add(value))
    }
    for (const c of e.children) if (typeof c !== 'string') look(c)
  }
  for (const tree of trees.values()) look(tree)
  if (asked.size === 0) return trees
  const given = new Map([...asked].map(([kind, names]) => [kind, new Map([...names].map((name, i) => [name, String((most.get(kind) ?? 0) + i + 1)]))]))
  const put = (e: Element): Element => {
    const owner = owners.get(e.name), value = owner === undefined ? undefined : e.attributes[owner[1]], next = owner === undefined || value === undefined ? undefined : given.get(owner[0])?.get(value)
    const children = e.children.map((c) => (typeof c === 'string' ? c : put(c))), same = children.every((c, i) => c === e.children[i])
    if (owner === undefined || next === undefined) return same ? e : withChildren(e, children)
    return { name: e.name, attributes: { ...e.attributes, [owner[1]]: next }, children }
  }
  return new Map([...trees].map(([path, tree]) => [path, put(tree)]))
}
