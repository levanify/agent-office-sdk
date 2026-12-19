import type { FontBook } from '@office/draw'
import { layOutInSteps, type DocumentPages, type PagesInSteps } from '../layout/document-pages.ts'
import type { Typing } from '../layout/typing.ts'
import type { DocReader } from '../model/doc.ts'
import { readBlockId } from '../model/ids.ts'
import type { Size } from './desk.ts'

export type { Typing }
export type LaidPages = DocumentPages
interface Asked { readonly doc: DocReader; readonly version: number; readonly typing: Typing | undefined; readonly pages: PagesInSteps }
const atOnce = 24

export class PageSource {
  readonly #fonts: FontBook
  #now: Asked | undefined
  #before: DocumentPages | undefined
  constructor(fonts: FontBook) { this.#fonts = fonts }
  get done(): boolean { return this.#now?.pages.done ?? false }
  readonly has = (doc: DocReader, typing: Typing | undefined): boolean => this.#now?.doc === doc && this.#now.version === doc.version && this.#now.typing === typing
  readonly forget = (): void => { this.#now = undefined; this.#before = undefined }
  readonly pages = (doc: DocReader, typing: Typing | undefined, lastSeen: number): LaidPages => {
    if (this.#now !== undefined && this.has(doc, typing)) return this.#now.pages
    const pages = layOutInSteps(doc, this.#fonts, this.#before, typing), end = performance.now() + atOnce
    this.#now = { doc, version: doc.version, typing, pages }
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
