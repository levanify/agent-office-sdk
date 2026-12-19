import { refuse, type RawEdit } from '@office/core'
import { citedLater, eachCitedAgain, linksAgain } from '@office/draw'
import { elementsOf, type Element } from '@office/ooxml'
import { controlled, locate } from './address.ts'
import type { DocReader } from './doc.ts'
import type { Step } from './steps.ts'
import { linksIn, lostLinks, type Invalid } from './targets.ts'
import { idOf } from './tree.ts'

type Holders = readonly string[]
const ownId = (e: Element): Holders => { const id = idOf(e); return id === undefined || e.name === 'w:tbl' || e.name === 'w:tr' ? [] : [id] }
function linkHolders(e: Element, above: Holders = []): readonly { readonly link: string; readonly holders: Holders }[] {
  const holders = [...above, ...ownId(e)]
  return e.name === 'w:p' ? linksIn([e]).map((link) => ({ link, holders })) : elementsOf(e).flatMap((c) => linkHolders(c, holders))
}
export interface Replaced { readonly before: readonly Element[]; readonly after: readonly Element[]; readonly linksMayGo: boolean | undefined; readonly later: readonly RawEdit[] | undefined }
export function linksReplaced(doc: DocReader, { before, after, linksMayGo, later }: Replaced): readonly Step[] | Invalid {
  const lost = lostLinks(doc, before, after)
  if (lost.length === 0 || linksMayGo === true) return lost
  const old = new Set(linksIn(before)), fresh = after.flatMap((e) => linkHolders(e)).filter(({ link }) => !old.has(link)).map(({ holders }) => holders)
  const still = new Set(linksIn(after)), stay = doc.margin.links.filter((l) => old.has(l.id) && still.has(l.id))
  const cited = citedLater(later, stay).flatMap((at) => { const spot = locate(doc, at.replace(/["“](?<=^[^"“]*["“]).+["”]$/s, '')); return spot === undefined ? [] : [[spot.block]] })
  const gone = lost.flatMap((step): readonly Holders[] => { const at = step.kind === 'link' ? controlled(doc, step.id) : undefined; return at === undefined ? [] : [(doc.storyOf(at.id)?.pathTo(at.id) ?? []).flatMap(ownId)] })
  return eachCitedAgain(gone, [...fresh, ...cited], (was, now) => now.some((id) => was.includes(id))) ? lost : refuse('invalid', linksAgain)
}
