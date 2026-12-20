import type { Element } from '@office/ooxml'
import type { FontBook } from '@office/draw'
import { flowInSteps, layOutInSteps, type DocumentPages, type PagesInSteps } from '../layout/document-pages.ts'
import type { Typing } from '../layout/typing.ts'
import type { DocReader } from '../model/doc.ts'
import { headingsOf } from '../model/headings.ts'
import { idOf } from '../model/tree.ts'
import { readBlockId } from '../model/ids.ts'
import type { Size } from './desk.ts'

export type { Typing }
export type LaidPages = DocumentPages
interface Folds { readonly folded: ReadonlySet<string>; readonly doc: DocReader; readonly version: number; readonly hidden: ReadonlySet<Element>; readonly under: ReadonlyMap<string, string> }
function foldedParts(doc: DocReader, folded: ReadonlySet<string>): Folds {
  const levels = new Map(headingsOf(doc).map((h) => [h.block, h.level])), open: { readonly block: string; readonly level: number }[] = []
  const hidden = new Set<Element>(), under = new Map<string, string>()
  for (const { id, element, kind } of doc.blocks) {
    const level = levels.get(id)
    if (level !== undefined) while ((open.at(-1)?.level ?? -1) >= level) open.pop()
    const parent = open.at(-1)
    if (parent !== undefined) {
      hidden.add(element)
      under.set(id, parent.block)
      if (kind === 'table') for (const p of doc.paragraphsOf(element)) {
        const child = idOf(p)
        if (child !== undefined) under.set(child, parent.block)
      }
    }
    if (level !== undefined && folded.has(id)) open.push({ block: id, level })
  }
  return { doc, version: doc.version, folded, hidden, under }
}
interface Asked { readonly width: number | undefined; readonly folded: ReadonlySet<string> | undefined; readonly doc: DocReader; readonly version: number; readonly typing: Typing | undefined; readonly pages: PagesInSteps }
const atOnce = 24

export class PageSource {
  readonly #fonts: FontBook
  #now: Asked | undefined
  #folds: Folds | undefined
  readonly visibility = (doc: DocReader, folded: ReadonlySet<string> | undefined): Folds | undefined => {
    if (folded === undefined || folded.size === 0) { this.#folds = undefined; return undefined }
    if (this.#folds?.doc !== doc || this.#folds.version !== doc.version || this.#folds.folded !== folded) this.#folds = foldedParts(doc, folded)
    return this.#folds
  }
  #before: DocumentPages | undefined
  constructor(fonts: FontBook) { this.#fonts = fonts }
  get done(): boolean { return this.#now?.pages.done ?? false }
  readonly has = (doc: DocReader, typing: Typing | undefined, folded?: ReadonlySet<string>, width?: number): boolean => this.#now?.doc === doc && this.#now.width === width && this.#now.folded === folded && this.#now.version === doc.version && this.#now.typing === typing
  readonly forget = (): void => { this.#now = undefined; this.#before = undefined }
  readonly pages = (doc: DocReader, typing: Typing | undefined, lastSeen: number, folded?: ReadonlySet<string>, width?: number): LaidPages => {
    if (this.#now !== undefined && this.has(doc, typing, folded, width)) return this.#now.pages
    const before = this.#now?.folded === folded && this.#now?.width === width ? this.#before : undefined, hidden = this.visibility(doc, folded)?.hidden
    const pages = width === undefined ? layOutInSteps(doc, this.#fonts, before, typing, hidden) : flowInSteps(doc, this.#fonts, width, before, typing, hidden)
    const end = performance.now() + atOnce
    this.#now = { doc, version: doc.version, typing, pages, folded, width }
    this.#before = pages
    pages.go(() => pages.isCurrent(lastSeen) || (performance.now() > end && pages.count > 0))
    return pages
  }
  readonly more = (milliseconds: number): boolean => {
    const pages = this.#now?.pages, end = performance.now() + milliseconds
    return pages === undefined || pages.go(() => performance.now() > end)
  }
  readonly reaches = (block: string): boolean => {
    const pages = this.#now?.pages, id = readBlockId(block), page = id === undefined ? undefined : pages?.pageOf(id)
    return pages === undefined || pages.done || page !== undefined && pages.isCurrent(page)
  }
  readonly whole = (): void => { this.#now?.pages.go() }
}
export const sizesOf = (pages: LaidPages): readonly Size[] => Array.from({ length: pages.count }, (_, i) => pages.sizeOf(i) ?? { width: 612, height: 792 })
