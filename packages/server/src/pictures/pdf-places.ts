import type { Instruction, PageDrawing, PageHeading, PagePoint, Pages } from '@office/draw'
import type PDFDocument from 'pdfkit'

type Entry = ReturnType<PDFDocument['outline']['addItem']>
const inner = '#'
export const innerName = (to: string): string | undefined => (to.startsWith(inner) ? to.slice(1) : undefined)
function* namesIn(instructions: readonly Instruction[]): Generator<string> {
  for (const instruction of instructions) {
    const name = instruction.kind === 'link' ? innerName(instruction.to) : undefined
    if (name !== undefined) yield name
    if ('inside' in instruction) yield* namesIn(instruction.inside)
  }
}
function slidesIn(pages: Pages): ReadonlyMap<string, PagePoint> {
  const found = new Map<string, PagePoint>()
  for (let i = 0; i < pages.count; i++) {
    const number = pages.page(i)?.sourceNumber
    if (number !== undefined && !found.has(String(number))) found.set(String(number), { page: i, x: 0, y: 0 })
  }
  return found
}
export class PdfPlaces {
  readonly #named = new Map<string, PagePoint>()
  readonly #headings: readonly PageHeading[]
  readonly #open: { readonly level: number; readonly entry: Entry }[] = []
  #last = ''
  constructor(pages: Pages) {
    this.#headings = pages.places?.headings() ?? []
    const slides = slidesIn(pages)
    for (let i = 0; i < pages.count; i++)
      for (const name of namesIn(pages.page(i)?.instructions ?? [])) {
        const point = this.#named.get(name) ?? pages.places?.named(name) ?? slides.get(name)
        if (point !== undefined) this.#named.set(name, point)
      }
  }
  readonly has = (name: string): boolean => this.#named.has(name)
  readonly write = (document: PDFDocument, index: number, page: PageDrawing): void => {
    for (const [name, point] of this.#named)
      if (point.page === index) document.addNamedDestination(name, 'XYZ', point.x, point.y, null)
    for (const heading of this.#headings) if (heading.page === index) this.#list(document, page, heading)
    if (this.#headings.length > 0 || page.title === '' || page.title === this.#last) return
    document.outline.addItem(page.title)
    this.#last = page.title
  }
  #list(document: PDFDocument, page: PageDrawing, { level, title, x, y }: PageHeading): void {
    while ((this.#open.at(-1)?.level ?? -1) >= level) this.#open.pop()
    const parent = this.#open.at(-1)?.entry ?? document.outline
    this.#open.push({ level, entry: parent.addItem(title, { top: y, left: page.width - x }) })
  }
}
