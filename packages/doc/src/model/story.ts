import { child, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'
import type { BlockId, PartPath } from './ids.ts'
import { idAttribute, idOf, withId } from './tree.ts'

const through: ReadonlySet<string> = new Set([
  'w:document',
  'w:body',
  'w:hdr',
  'w:ftr',
  'w:footnotes',
  'w:endnotes',
  'w:footnote',
  'w:endnote',
  'w:tbl',
  'w:tr',
  'w:tc',
  'w:tblGrid',
  'w:sdt',
  'w:sdtContent',
  'w:customXml',
  'w:ins',
  'w:del',
  'w:moveFrom',
  'w:moveTo',
])
export const isThrough = (name: string): boolean => through.has(name)

const needs = (e: Element): boolean =>
  idOf(e) === undefined && (e.name === 'w:sectPr' || !/Pr$|PrEx$|^w:tblGrid$|^w:document$/.test(e.name))
export function seated(e: Element, next: () => BlockId): Element {
  const own = needs(e) ? withId(e, next()) : e
  return through.has(e.name)
    ? withChildren(
        own,
        elementsOf(own).map((c) => seated(c, next)),
      )
    : own
}
export function idsIn(e: Element): readonly BlockId[] {
  const found: BlockId[] = []
  const walk = (x: Element): void => {
    const id = idOf(x)
    if (id !== undefined) found.push(id)
    if (through.has(x.name)) for (const c of x.children) if (typeof c !== 'string') walk(c)
  }
  walk(e)
  return found
}
interface IdChanges {
  readonly gone: readonly BlockId[]
  readonly made: readonly BlockId[]
}
const noChanges: Readonly<IdChanges> = { gone: [], made: [] }
function idChanges(was: Element, now: Element): IdChanges {
  if (was === now) return noChanges
  const a = idOf(was),
    b = idOf(now),
    old = elementsOf(was),
    next = elementsOf(now)
  if (was.name !== now.name || !through.has(was.name)) return { gone: idsIn(was), made: idsIn(now) }
  const own = { gone: a === undefined || a === b ? [] : [a], made: b === undefined || a === b ? [] : [b] }
  if (old.length !== next.length) {
    const before = new Set(old),
      after = new Set(next)
    return {
      gone: [...own.gone, ...old.flatMap((c) => (after.has(c) ? [] : idsIn(c)))],
      made: [...own.made, ...next.flatMap((c) => (before.has(c) ? [] : idsIn(c)))],
    }
  }
  const inside = old.flatMap((c, i) => {
    const other = next[i]
    return other === undefined || other === c ? [] : [idChanges(c, other)]
  })
  return {
    gone: [...own.gone, ...inside.flatMap((c) => c.gone)],
    made: [...own.made, ...inside.flatMap((c) => c.made)],
  }
}
export function reseated(e: Element, next: () => BlockId): Element {
  const own = idOf(e) === undefined ? e : withId(e, next())
  return through.has(e.name)
    ? withChildren(
        own,
        own.children.map((c) => (typeof c === 'string' ? c : reseated(c, next))),
      )
    : own
}

type Change = (e: Element) => readonly Element[]
function above(e: Element, id: BlockId): readonly Element[] | undefined {
  if (idOf(e) === id) return [e]
  if (!through.has(e.name)) return undefined
  for (const c of e.children)
    if (typeof c !== 'string') {
      const found = above(c, id)
      if (found !== undefined) return [e, ...found]
    }
  return undefined
}
function below(e: Element, id: BlockId): readonly Element[] | undefined {
  if (!through.has(e.name)) return undefined
  for (const c of e.children) if (typeof c !== 'string' && c.attributes[idAttribute] === id) return [c]
  for (const c of e.children)
    if (typeof c !== 'string' && idOf(c) === undefined) {
      const found = below(c, id)
      if (found !== undefined) return [c, ...found]
    }
  return undefined
}
class Parents {
  readonly #of = new Map<BlockId, BlockId>()
  readonly read = (e: Element, inside?: BlockId): void => {
    const own = idOf(e)
    if (own !== undefined && inside !== undefined) this.#of.set(own, inside)
    if (through.has(e.name)) for (const c of e.children) if (typeof c !== 'string') this.read(c, own ?? inside)
  }
  readonly forget = (id: BlockId): void => {
    this.#of.delete(id)
  }
  readonly pathTo = (top: Element, id: BlockId): readonly Element[] | undefined => {
    const known = this.#known(top, id)
    if (known !== undefined) return known
    const path = above(top, id)
    path?.map(idOf).reduce((inside, own) => {
      if (own !== undefined && inside !== undefined) this.#of.set(own, inside)
      return own ?? inside
    }, undefined)
    return path
  }
  #known(top: Element, id: BlockId): readonly Element[] | undefined {
    const ids: BlockId[] = [],
      first = idOf(top)
    for (let at: BlockId | undefined = id; at !== first; at = this.#of.get(at)) {
      if (at === undefined || ids.length > deepest) return undefined
      ids.push(at)
    }
    const path = [top]
    for (const next of ids.reverse()) {
      const step = below(path.at(-1) ?? top, next)
      if (step === undefined) return undefined
      path.push(...step)
    }
    return path
  }
}
const deepest = 1_000
export class Story {
  readonly path: PartPath
  readonly id: BlockId
  readonly inBody: boolean
  #root: Element
  #children: readonly Node[]
  readonly #owner = new Map<BlockId, BlockId>()
  readonly #parents = new Parents()
  #places: ReadonlyMap<BlockId, number> | undefined
  constructor(path: PartPath, root: Element) {
    const container = child(root, 'w:body') ?? root,
      id = idOf(container)
    if (id === undefined) throw new Error('This part has no IDs yet')
    this.path = path
    this.id = id
    this.inBody = container !== root
    this.#root = root
    this.#children = container.children
    for (const c of elementsOf(container)) this.#own(c)
  }
  get container(): Element {
    return { ...(this.inBody ? (child(this.#root, 'w:body') ?? this.#root) : this.#root), children: this.#children }
  }
  get tree(): Element {
    return this.inBody
      ? withChildren(
          this.#root,
          this.#root.children.map((c) => (typeof c !== 'string' && c.name === 'w:body' ? this.container : c)),
        )
      : this.container
  }
  get blocks(): readonly Element[] {
    return this.#children.filter((c) => typeof c !== 'string')
  }
  get nodes(): readonly Node[] {
    return this.#children
  }
  has(id: BlockId): boolean {
    return id === this.id || this.#owner.has(id)
  }
  place(id: BlockId): number | undefined {
    const top = this.#owner.get(id)
    return top === undefined ? undefined : this.#index().get(top)
  }
  find(id: BlockId): Element | undefined {
    const top = this.#top(id)
    return id === this.id ? this.container : top === undefined ? undefined : this.#parents.pathTo(top, id)?.at(-1)
  }
  around(id: BlockId): readonly Element[] {
    const at = this.place(id),
      isElement = (c: Node): boolean => typeof c !== 'string'
    if (at === undefined) return []
    let from = at - 1,
      to = at + 1
    while (from > 0 && !isElement(this.#children[from] ?? '')) from--
    while (to < this.#children.length && !isElement(this.#children[to] ?? '')) to++
    return this.#children.slice(Math.max(0, from), to + 1).filter((c) => typeof c !== 'string')
  }
  pathTo(id: BlockId): readonly Element[] {
    const top = this.#top(id)
    return top === undefined ? [] : (this.#parents.pathTo(top, id) ?? [])
  }
  change(id: BlockId, change: Change): void {
    const at = this.place(id),
      top = at === undefined ? undefined : this.#children[at]
    if (id === this.id) {
      const [next] = change(this.container)
      if (next !== undefined) this.#put(0, this.#children.length, next.children)
      return
    }
    if (at === undefined || top === undefined || typeof top === 'string')
      throw new Error('That block is not in this document')
    const path = this.#parents.pathTo(top, id),
      target = path?.at(-1)
    if (path === undefined || target === undefined) throw new Error('That block is not in this document')
    this.#put(
      at,
      at + 1,
      path.reduceRight<readonly Element[]>((made, e, i) => {
        const inner = path[i + 1],
          seat = inner === undefined ? -1 : e.children.indexOf(inner)
        return seat < 0
          ? made
          : [withChildren(e, [...e.children.slice(0, seat), ...made, ...e.children.slice(seat + 1)])]
      }, change(target)),
    )
  }
  #put(from: number, to: number, next: readonly Node[]): void {
    const before = this.#children.slice(from, to),
      [only] = next,
      [old] = before
    this.#children = [...this.#children.slice(0, from), ...next, ...this.#children.slice(to)]
    if (
      next.length === 1 &&
      before.length === 1 &&
      only !== undefined &&
      old !== undefined &&
      typeof only !== 'string' &&
      typeof old !== 'string'
    ) {
      const [key] = this.#keyOf(only)
      if (key !== undefined && key === this.#keyOf(old)[0]) {
        const { gone, made } = idChanges(old, only)
        for (const id of gone) {
          this.#owner.delete(id)
          this.#parents.forget(id)
        }
        for (const id of [key, ...made]) this.#owner.set(id, key)
        return
      }
    }
    for (const c of before)
      if (typeof c !== 'string')
        for (const id of [...idsIn(c), ...this.#keyOf(c)]) {
          this.#owner.delete(id)
          this.#parents.forget(id)
        }
    for (const c of next) if (typeof c !== 'string') this.#own(c)
    this.#places = undefined
  }
  #keyOf(c: Element): readonly BlockId[] {
    const own = idOf(c) ?? idsIn(c)[0]
    return own === undefined ? [] : [own]
  }
  #own(c: Element): void {
    const [key] = this.#keyOf(c)
    if (key !== undefined) for (const id of idsIn(c)) this.#owner.set(id, key)
    this.#parents.read(c)
  }
  #index(): ReadonlyMap<BlockId, number> {
    this.#places ??= new Map(
      this.#children.flatMap((c, i) => (typeof c === 'string' ? [] : this.#keyOf(c).map((key) => [key, i] as const))),
    )
    return this.#places
  }
  #top(id: BlockId): Element | undefined {
    const at = this.place(id),
      top = at === undefined ? undefined : this.#children[at]
    return typeof top === 'string' ? undefined : top
  }
}
export type StoryReader = Omit<Story, 'change'>
