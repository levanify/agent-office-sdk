import type { Element } from '@office/ooxml'
import { idOf } from '../model/tree.ts'
import type { KnownBlock, LayoutWork } from './layout-work.ts'
import { keyOf } from './shown-paragraph.ts'
import type { Around } from './stack.ts'
import type { BlockStrips, Carry, Floats } from './strips.ts'

const most = 4
const sameFloats = (a: Floats, b: Floats): boolean => a === b || (a.until === b.until && a.left === b.left && a.right === b.right && a.barriers.length === b.barriers.length && a.barriers.every((x, i) => x.from === b.barriers[i]?.from && x.to === b.barriers[i].to))
const sameCarry = (a: Carry, b: Carry): boolean => a.after === b.after && sameFloats(a.floats, b.floats)
const changes = ({ doc }: LayoutWork, e: Element): boolean => { const { fields, notes, objects } = doc.holds(e); return fields || notes || objects }
function wordsOf(e: Element, work: LayoutWork): string {
  let words = ''
  for (const p of work.doc.paragraphsOf(e)) {
    const id = idOf(p), label = id === undefined ? undefined : work.doc.label(id)
    words += label !== undefined || changes(work, p) ? `${keyOf(p, label, work)}\n` : '\n'
  }
  return words
}
export function keptBlock(e: Element, { previous, next, carry, width }: Around, work: LayoutWork, make: () => BlockStrips): BlockStrips {
  const { doc, memory: { blocks }, rules, inside, on, path, cell, grid, noteShown, typed } = work, { formatting, labels } = doc
  if (typed !== undefined && e.name === 'w:tbl' && doc.paragraphsOf(e).includes(typed.from)) return make()
  const known = blocks.get(e) ?? [], changing = changes(work, e)
  let words: string | undefined
  for (const k of known) {
    if (k.previous !== previous || k.next !== next || k.width !== width || k.formatting !== formatting || k.rules !== rules || k.inside !== inside || k.on !== on || k.path !== path || k.cell !== cell || k.grid !== grid || k.noteShown !== noteShown || !sameCarry(k.carry, carry)) continue
    if (k.labels === labels && !changing) return k.made
    words ??= wordsOf(e, work)
    if (k.words !== words) continue
    if (k.labels !== labels) blocks.set(e, [{ ...k, labels }, ...known.filter((x) => x !== k)])
    return k.made
  }
  const made = make(), one: KnownBlock = { previous, next, carry, width, formatting, rules, inside, on, path, cell, grid, noteShown, labels, words: words ?? wordsOf(e, work), made }
  blocks.set(e, [one, ...known.slice(0, most - 1)])
  return made
}
