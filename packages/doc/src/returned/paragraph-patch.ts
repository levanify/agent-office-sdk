import { child, element, everyElement, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { joinedRuns } from '../model/inline-tree.ts'
import type { Making } from '../model/making.ts'
import { linkTag } from '../model/targets.ts'
import { stepsBetween } from '../model/text-steps.ts'
import { linkPlace } from '../model/places.ts'
import { drop, idOf, put, valueOf, withProperties } from '../model/tree.ts'
import { anchorsMoved } from './anchors.ts'
import { beadsOf, threaded, type Bead, type Item } from './beads.ts'
import { Carried, isOwnControl } from './carried.ts'
import { lookOf, type Comparison, type Outcome, type Where } from './comparison.ts'
import { contentIn, isTrack, nameIn, oldOfNow, strung, type KeptBead, type Move, type ParagraphChange, type Placed } from './paragraph-changes.ts'
import { signed, withChanges, type PropertyChange } from './properties.ts'

const endings = /^w:(bookmarkEnd|commentRangeEnd|commentReference|proofErr|annotationRef)$/
const linkOf = (b: Bead): Element | undefined => b.around.find(isOwnControl)
const renamed = (e: Element, deleted: boolean): Element => {
  const name = deleted ? (e.name === 'w:t' ? 'w:delText' : e.name === 'w:instrText' ? 'w:delInstrText' : e.name) : e.name === 'w:delText' ? 'w:t' : e.name === 'w:delInstrText' ? 'w:instrText' : e.name
  return name === e.name ? e : { ...e, name }
}
const inState = (items: readonly Item[], deleted: boolean): readonly Item[] => items.map(({ run, node }) => { const next = renamed(node, deleted); return next === node ? { run, node } : { run, node: next } })

interface Patching { readonly cmp: Comparison; readonly where: Where; readonly carried: Carried; readonly mine: readonly Element[]; readonly cs: readonly Element[]; readonly moves: readonly Move[] }
class Patch {
  readonly #it: Patching
  readonly #wrappers = new Map<Element, Element | undefined>()
  readonly #runs = new Map<Element, Element>()
  readonly #changed = new Map<string, Element>()
  readonly #alike = new Map<string, Element>()
  readonly #numbers = new Map<Element, number>()
  constructor(it: Patching) { this.#it = it }
  #number(e: Element): number { const known = this.#numbers.get(e) ?? this.#numbers.size; this.#numbers.set(e, known); return known }
  #lookKey({ bead, paragraph }: Placed): string | undefined { const run = bead.items[0]?.run, p = this.#it.cs[paragraph]; return run === undefined || p === undefined ? undefined : `${paragraph} ${signed(child(child(run, 'w:rPr'), 'w:rPrChange'))} ${JSON.stringify(lookOf(this.#it.cmp, 'came', { run, paragraph: p }, this.#it.where.cameInside))}` }
  readonly learn = (move: KeptBead, mine: Bead): void => {
    const run = mine.items[0]?.run, key = this.#lookKey(move.came)
    for (const theirs of move.came.bead.around) { const own = mine.around.find((e) => e.name === theirs.name && !isTrack(e)); if (own !== undefined && !move.link && !this.#wrappers.has(theirs)) this.#wrappers.set(theirs, own) }
    if (run !== undefined && key !== undefined && !mine.around.some(isTrack)) this.#alike.set(key, this.#look(run, move.look))
  }
  #look(run: Element, changes: readonly PropertyChange[]): Element {
    if (changes.length === 0) return run
    const key = `${this.#number(run)} ${changes.map((c) => `${c.name}${c.to === undefined ? '' : this.#number(c.to)}`).join(' ')}`, made = this.#changed.get(key) ?? withProperties(run, 'w:rPr', (look) => withChanges(look, changes, this.#it.carried.element))
    this.#changed.set(key, made)
    return made
  }
  #around(all: readonly Element[]): readonly Element[] {
    return all.flatMap((e) => {
      if (!this.#wrappers.has(e)) this.#wrappers.set(e, e.name === 'w:sdtContent' ? element('w:sdtContent') : this.#it.carried.wrapper(e))
      return this.#wrappers.get(e) ?? []
    })
  }
  #holders({ bead }: Placed): readonly Element[] {
    const all = this.#around(bead.around.filter((e) => !isOwnControl(e) || this.#wrappers.get(e) !== undefined))
    return all.filter((e, i) => e.name !== 'w:sdtContent' || all[i - 1]?.name === 'w:sdt')
  }
  readonly made = (placed: Placed): Bead => {
    const { bead } = placed, around = this.#holders(placed), deleted = around.some((e) => e.name === 'w:del'), key = this.#lookKey(placed), alike = key === undefined ? undefined : this.#alike.get(key)
    const runOf = (run: Element | undefined): Element | undefined => {
      if (run === undefined) return undefined
      if (alike !== undefined && bead.kind === 'letter') return alike
      const known = this.#runs.get(run) ?? this.#it.carried.element(withChildren(run, run.children.filter((c) => typeof c !== 'string' && c.name === 'w:rPr'))) ?? element('w:r')
      this.#runs.set(run, known)
      return known
    }
    if (bead.kind === 'letter') return { ...bead, around, items: inState(bead.items.map(({ run, node }) => ({ run: runOf(run), node })), deleted) }
    return { ...bead, around, items: bead.items.flatMap(({ run, node }) => { const next = this.#it.carried.element(node); return next === undefined ? [] : [{ run: runOf(run), node: renamed(next, deleted) }] }) }
  }
  readonly kept = (move: KeptBead, mine: Bead): Bead => {
    const own = mine.items.map(({ run, node }) => ({ run: run === undefined ? undefined : this.#look(run, move.look), node })), theirs = move.came.bead
    let { around } = mine, items: readonly Item[] = own
    if (move.link) around = [...around.filter((e) => e.name !== 'w:hyperlink'), ...this.#around(theirs.around.filter((e) => e.name === 'w:hyperlink'))].sort((a, b) => Number(isTrack(a)) - Number(isTrack(b)))
    if (move.track) { around = [...around.filter((e) => !isTrack(e)), ...this.#around(theirs.around.filter(isTrack))]; items = inState(items, around.some((e) => e.name === 'w:del')) }
    if (move.thing) items = items.map(({ run, node }) => { const next = theirs.items[0] === undefined ? undefined : this.#it.carried.element(theirs.items[0].node); return { run, node: next === undefined ? node : numberedLike(next, node) } })
    return around === mine.around && items === own && move.look.length === 0 ? mine : { ...mine, around, items }
  }
}
function numberedLike(next: Element, old: Element): Element {
  const id = [...everyElement(old)].find((e) => e.name === 'wp:docPr')?.attributes['id']
  const put = (e: Element): Element => (e.name === 'wp:docPr' ? withAttributes(e, { id }) : { ...e, children: e.children.map((c) => (typeof c === 'string' ? c : put(c))) })
  return id === undefined ? next : put(next)
}
const cutFields = (all: readonly Element[]): string => all.map((p) => beadsOf(p, () => '').filter((b) => b.kind === 'mark' && b.key === 'w:fldChar').map((b) => b.items[0]?.node.attributes['w:fldCharType']).join()).join('|').replace(/\|+$/, '')
export const cannot = 'cannot'
export interface Made { readonly after: readonly Element[]; readonly outcome: Outcome }
export function patched(cmp: Comparison, where: Where, making: Making, now: DocReader, mine: readonly Element[], gs: readonly Element[], cs: readonly Element[], change: ParagraphChange): Made | typeof cannot {
  const carried = new Carried(cmp, making, where.came), all = strung(now, where.gave, mine), own = contentIn(all), given = contentIn(strung(cmp.gave, where.gave, gs)), mineOfGave = oldOfNow(own, given), patch = new Patch({ cmp, where, carried, mine, cs, moves: change.moves })
  if (given.some((_, i) => !mineOfGave.has(i))) return cannot
  const index = new Map(all.map((x, i) => [x, i])), seatOf = (gave: number): number => { const x = own[mineOfGave.get(gave) ?? -1]; return x === undefined ? -1 : index.get(x) ?? -1 }
  const out: Bead[][] = cs.map(() => []), from = new Map<Bead, Placed>()
  for (const move of change.moves) if (move.kind === 'kept') { const x = all[seatOf(move.gave)]; if (x !== undefined) patch.learn(move, x.bead) }
  const push = (to: number, bead: Bead, was?: Placed): void => { out[to]?.push(bead); if (was !== undefined) from.set(bead, was) }
  let at = 0, to = 0
  const passUntil = (end: number): void => { for (; at < end; at++) { const x = all[at]; if (x !== undefined) push(to, x.bead, x) } }
  const isCut = cutFields(gs) !== cutFields(cs)
  if (isCut) for (const [i, c] of cs.entries()) { const whole = carried.element(c); if (whole !== undefined) out[i]?.push(...beadsOf(whole, nameIn(now, where.gave))) }
  else for (const move of change.moves) {
    if (move.kind === 'made') {
      while (at < all.length && all[at]?.bead.kind === 'mark' && endings.test(all[at]?.bead.key ?? '')) passUntil(at + 1)
      to = move.came.paragraph
      push(to, patch.made(move.came))
      continue
    }
    const seat = seatOf(move.gave), x = all[seat]
    if (x === undefined) return cannot
    if (move.kind === 'kept' && move.came.paragraph !== to) { while (at < seat && endings.test(all[at]?.bead.key ?? '')) passUntil(at + 1); to = move.came.paragraph }
    passUntil(seat)
    at = seat + 1
    if (move.kind === 'kept') push(to, patch.kept(move, x.bead), x)
  }
  if (!isCut) passUntil(all.length)
  const lost = lostLinks(all.map((x) => x.bead), out.flat()), freed = out.map((beads) => beads.map((b): Bead => { const link = linkOf(b); if (link === undefined || !lost.has(link)) return b; const next = { ...b, around: b.around.filter((e, i) => e !== link && b.around[i - 1] !== link) }, was = from.get(b); if (was !== undefined) from.set(next, was); return next }))
  const after = cs.flatMap((c, i): readonly Element[] => {
    const base = i === 0 ? mine[0] : undefined, ownSettings = child(base, 'w:pPr')
    if (base === undefined) { const made = carried.element(withChildren(c, c.children.filter((x) => typeof x !== 'string' && x.name === 'w:pPr'))); return made === undefined ? [] : [joinedRuns(withChildren(made, threaded(child(made, 'w:pPr'), freed[i] ?? [])))] }
    const changedSettings = change.settings.length + change.mark.length === 0 ? ownSettings : child(withProperties({ name: 'w:p', attributes: {}, children: ownSettings === undefined ? [] : [ownSettings] }, 'w:pPr', (s) => withMark(withChanges(s, change.settings, carried.element), change.mark, carried)), 'w:pPr')
    const id = idOf(c), known = idOf(base)
    if (id !== undefined && known !== undefined) cmp.seat(id, known)
    return [joinedRuns({ ...base, children: threaded(changedSettings, freed[i] ?? []) })]
  })
  const steps = [...stepsBetween(now, mine, after)], asks = [...lost].flatMap((control) => {
    const id = (valueOf(child(control, 'w:sdtPr'), 'w:tag') ?? '').slice(7), link = now.margin.links.find((l) => l.id === id), block = mine.find((p) => [...everyElement(p)].some((e) => e.attributes['w:val'] === linkTag(id))), home = block === undefined ? undefined : idOf(block)
    if (link === undefined || home === undefined) return []
    steps.push({ kind: 'link', id: link.id, link: null })
    return [{ place: linkPlace(cmp.mine, home, id), why: 'This number was linked to another file, and it was changed or deleted in Office. What was typed there was taken over, and the link was removed. Link it again if it should follow its source' }]
  })
  const moved = anchorsMoved(now, mine, after, freed, from, all)
  return { after, outcome: { steps: [...steps, ...moved.steps], asks: [...asks, ...moved.asks], comments: moved.comments } }
}
const withMark = (settings: Element, changes: readonly PropertyChange[], carried: Carried): Element => {
  if (changes.length === 0) return settings
  const next = withChanges(child(settings, 'w:rPr') ?? element('w:rPr'), changes, (e) => carried.element(e))
  return next.children.length === 0 ? drop(settings, 'w:rPr') : put(settings, next)
}
function lostLinks(before: readonly Bead[], after: readonly Bead[]): ReadonlySet<Element> {
  const said = (all: readonly Bead[]): ReadonlyMap<Element, string> => { const out = new Map<Element, string>(); for (const b of all) { const link = linkOf(b); if (link !== undefined && b.kind !== 'mark') out.set(link, (out.get(link) ?? '') + b.key) } return out }
  const now = said(after)
  return new Set([...said(before)].filter(([link, text]) => now.get(link) !== text).map(([link]) => link))
}
