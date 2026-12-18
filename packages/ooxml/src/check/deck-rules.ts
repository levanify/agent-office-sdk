import type { OfficePackage } from '../package/office-package.ts'
import { attribute, child, childrenOf, numberAt, type Element } from '../xml/element.ts'
import { found, type Fault, type Found } from './fault.ts'
import { relationName } from './package-relations.ts'

const firstSlide = 256, firstMaster = 2_147_483_648
const same = (what: string, all: readonly string[]): readonly Found[] => all.length === new Set(all).size ? [] : [found('same id', what, 'Two have the same ID')]
export function checkDeck(pkg: OfficePackage, path: string, read: (path: string) => { readonly tree: Element } | undefined): readonly Fault[] {
  const deck = read(path)?.tree, faults: Fault[] = [], add = (part: string, list: readonly Found[]): void => { for (const f of list) faults.push({ ...f, part }) }, relations = pkg.relations(path)
  if (deck === undefined) return faults
  const slides = childrenOf(child(deck, 'p:sldIdLst'), 'p:sldId'), masters = childrenOf(child(deck, 'p:sldMasterIdLst'), 'p:sldMasterId'), targets = slides.map((s) => relations.find((r) => r.id === attribute(s, 'r:id'))?.target)
  add(path, [
    ...same('slide', slides.map((s) => attribute(s, 'id') ?? '')), ...slides.filter((s) => (numberAt(s, 'id') ?? 0) < firstSlide || (numberAt(s, 'id') ?? 0) >= firstMaster).map(() => found('number out of range', 'p:sldId', 'The ID of a slide is outside its range')),
    ...targets.filter((t) => t === undefined).map(() => found('missing part', 'p:sldId', 'This slide has no part')), ...(new Set(targets).size === targets.length ? [] : [found('same id', 'slide part', 'Two slides use the same part')]), ...(masters.length === 0 ? [found('missing element', 'p:sldMasterIdLst', 'A deck needs a master')] : []),
  ])
  const layouts = masters.flatMap((m) => {
    const master = relations.find((r) => r.id === attribute(m, 'r:id'))?.target
    return [attribute(m, 'id') ?? '', ...childrenOf(child(master === undefined ? undefined : read(master)?.tree, 'p:sldLayoutIdLst'), 'p:sldLayoutId').map((l) => attribute(l, 'id') ?? '')]
  })
  add(path, same('master or layout', layouts.filter((id) => id !== '')))
  for (const slide of targets) if (slide !== undefined && pkg.relations(slide).filter((r) => relationName(r) === 'slideLayout').length !== 1) add(slide, [found('relation without target', 'slideLayout', 'A slide needs exactly one layout')])
  return faults
}
