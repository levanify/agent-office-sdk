import { placeFrom, type Place, type Recorded } from '@office/core'
import { elementsOf } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { readBlocks, readKept, Steps } from '../model/steps.ts'
import { idOf } from '../model/tree.ts'
import { shorter, textOfBlock } from './block-words.ts'
import { blockIn, placeAt, shownAt } from './places.ts'

export interface ChangedPlace { readonly place: Place; readonly shownAt: string; readonly text?: string }
const added = (doc: DocReader, recorded: Recorded): readonly Place[] => recorded.edits.flatMap((e) => {
  const read = Steps.safeParse(e.recorded)
  return !read.success ? [] : read.data.steps.flatMap((s) => (s.kind === 'put' ? readBlocks(s.xml) : s.kind === 'part' && s.part?.xml !== undefined && /\.(header|footer)\+xml$/.test(s.part.type) ? elementsOf(readKept(s.part.xml)) : [])).flatMap((b) => placeAt(doc, idOf(b)) ?? [])
})
export function changed(doc: DocReader, recorded: Recorded): readonly ChangedPlace[] {
  const written = recorded.touched.flatMap((t) => ('writes' in t && t.what !== 'meaning' ? [t.writes] : []))
  const places = new Map<string, ChangedPlace>()
  for (const place of [...written, ...added(doc, recorded)]) {
    const home = blockIn(doc, place), at = shownAt(doc, place), own = home === undefined ? place : placeFrom(doc.placeOf(home.id)), text = home === undefined || home.element.name === 'w:body' || home.element.name === 'w:sectPr' ? '' : shorter(textOfBlock(doc, home.element), 300)
    if (at !== undefined) places.set(own, { place: own, shownAt: at, ...(text === '' ? {} : { text }) })
  }
  return [...places.values()]
}
