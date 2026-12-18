import type { DocReader } from '../model/doc.ts'
import { readSpot } from '../model/address.ts'
import { readBlockId } from '../model/ids.ts'
import { blockIn } from '../read/places.ts'
import { placeFrom } from '@office/core'
import type { Desk } from './desk.ts'
import { frameOnDesk, pagesSeen } from './desk.ts'
import type { DocView } from './doc-view.ts'
import type { LaidPages } from './page-source.ts'

export interface MarginMark { readonly key: string; readonly comments: readonly string[]; readonly x: number; readonly y: number; readonly by: string; readonly says: string }
export interface OtherCaret { readonly key: string; readonly name: string; readonly colour: string; readonly frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number } }
export const paragraphOf = (doc: DocReader, anchor: string): string | undefined => { const spot = readSpot(anchor), e = spot === undefined ? undefined : doc.find(spot.block); return e === undefined ? undefined : e.name === 'w:p' ? spot?.block : doc.paragraphsOf(e)[0]?.attributes['k'] }

export class MarginMarks {
  #marks: readonly MarginMark[] = []
  #carets: readonly OtherCaret[] = []
  get marks(): readonly MarginMark[] { return this.#marks }
  get carets(): readonly OtherCaret[] { return this.#carets }
  readonly place = (view: DocView, desk: Desk, laid: LaidPages): void => {
    const marks = marksOn(view, desk, laid), carets = caretsOn(view, desk, laid)
    if (JSON.stringify(marks) !== JSON.stringify(this.#marks)) this.#marks = marks
    if (JSON.stringify(carets) !== JSON.stringify(this.#carets)) this.#carets = carets
  }
}
function marksOn({ doc }: DocView, desk: Desk, laid: LaidPages): readonly MarginMark[] {
  const open = doc.margin.comments.filter((c) => c.open)
  if (open.length === 0) return []
  const out = new Map<string, MarginMark>(), at = new Map<string, { readonly page: number; readonly top: number }>()
  for (const page of pagesSeen(desk)) for (const line of laid.linesOn(page.index)) if (!at.has(line.block)) at.set(line.block, { page: page.index, top: line.top })
  for (const c of open) {
    const block = paragraphOf(doc, c.at), seat = block === undefined ? undefined : at.get(block), page = seat === undefined ? undefined : desk.pages[seat.page]
    if (block === undefined || seat === undefined || page === undefined) continue
    const before = out.get(block), y = page.top + seat.top * desk.scale - desk.y, x = Math.min(page.left + page.width, desk.x + desk.width) - 34 - desk.x
    out.set(block, before === undefined ? { key: block, comments: [c.id], x, y, by: c.byName, says: c.text.slice(0, 120) } : { ...before, comments: [...before.comments, c.id] })
  }
  return [...out.values()]
}
function caretsOn({ host, doc, writing }: DocView, desk: Desk, laid: LaidPages): readonly OtherCaret[] {
  const { people, me } = host.view(), seen = pagesSeen(desk), first = seen[0]?.index ?? 0, last = seen.at(-1)?.index ?? 0
  return people.flatMap((person): readonly OtherCaret[] => {
    if (person.place === undefined || person.connection === me?.connection) return []
    const home = blockIn(doc, placeFrom(person.place)), block = readBlockId(home?.element.attributes['k'])
    if (home?.element.name !== 'w:p' || block === undefined) return []
    const caret = laid.caretAt({ block, offset: Number(/\/at_(\d+)$/.exec(person.place)?.[1] ?? 0) }, writing.near)
    if (caret === undefined || caret.page < first || caret.page > last) return []
    const frame = frameOnDesk(desk, caret.page, { x: caret.x, y: caret.top, width: 1, height: caret.height })
    return frame === undefined ? [] : [{ key: person.connection, name: person.name, colour: person.colour, frame: { ...frame, x: frame.x - desk.x, y: frame.y - desk.y } }]
  })
}
