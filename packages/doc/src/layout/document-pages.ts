import { ParagraphCache, type FontBook, type PageDrawing, type Pages } from '@office/draw'
import { child, childrenOf, elementsOf, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { flowing, paragraphsIn, type Section } from '../model/flow.ts'
import { noLayers } from '../model/formatting.ts'
import type { BlockId } from '../model/ids.ts'
import type { PageShape } from '../model/measures.ts'
import { numberText } from '../model/number-text.ts'
import { edgePath, evenPages, type EdgeKind } from '../model/section-changes.ts'
import { idOf, lengthOf, switchOf, valueOf, wholeOf } from '../model/tree.ts'
import { Kept, type LayoutMemory, type LayoutRules, type LayoutWork, type PageParts, type Whereabouts } from './layout-work.ts'
import type { NoteRoom } from './fill-column.ts'
import { drawParts, notExactIn, sameParts } from './page-parts.ts'
import { paginate, type LaidPage } from './paginate.ts'
import { textsIn } from './draw-strips.ts'
import { TextPlaces, type BlockCaret, type BlockPlace, type PageFrame } from './text-places.ts'
import { bottomOnPage } from './float-place.ts'
import { stackOf } from './stack.ts'
import { placedDown, type PlacedStrip, type Stack } from './strips.ts'
import { noteKey } from './shown-paragraph.ts'

export interface DocumentPages extends Pages {
  readonly pageOf: (block: BlockId) => number | undefined
  readonly numberOf: (block: BlockId) => string | undefined
  readonly placeAt: (page: number, x: number, y: number) => BlockPlace | undefined
  readonly caretAt: (place: BlockPlace) => BlockCaret | undefined
  readonly framesOf: (from: BlockPlace, to: BlockPlace) => readonly PageFrame[]
  readonly memory: LayoutMemory
  readonly parts: (index: number) => PageParts | undefined
}
const newMemory = (fonts: FontBook): LayoutMemory => ({ cache: new ParagraphCache(fonts), paragraphs: new WeakMap(), looks: new WeakMap(), drawn: new Kept() })

const narrowestSpace = 0.75
function rulesOf(doc: DocReader): LayoutRules {
  const settings = doc.tree(doc.related('settings') ?? ''), compat = child(settings, 'w:compat'), version = childrenOf(compat, 'w:compatSetting').find((e) => e.attributes['w:name'] === 'compatibilityMode')?.attributes['w:val']
  const mode = wholeOf(version) ?? 12
  return { version: mode, justify: { alsoBeforeBreaks: switchOf(compat, 'w:doNotExpandShiftReturn') !== true, narrowestSpace: mode >= 15 ? narrowestSpace : 1 }, gapsAdd: switchOf(compat, 'w:doNotUseHTMLParagraphAutoSpacing') === true, gridInTables: switchOf(compat, 'w:adjustLineHeightInTable') === true, tabEvery: lengthOf(valueOf(settings, 'w:defaultTabStop')) ?? 36, even: evenPages(doc) }
}
interface Notes { readonly numbers: ReadonlyMap<string, string>; readonly elements: ReadonlyMap<string, Element>; readonly separator: Element | undefined; readonly ends: readonly string[]; readonly paths: Readonly<Record<'f' | 'e', string>> }
function notesOf(doc: DocReader): Notes {
  const numbers = new Map<string, string>(), elements = new Map<string, Element>(), ends: string[] = [], paths = { f: doc.related('footnotes') ?? '', e: doc.related('endnotes') ?? '' }, settings = doc.tree(doc.related('settings') ?? ''), last = doc.sections.at(-1)?.properties
  const look = (name: string, usual: string): string => valueOf(child(last, name), 'w:numFmt') ?? valueOf(child(settings, name), 'w:numFmt') ?? usual, first = look('w:footnotePr', 'decimal'), end = look('w:endnotePr', 'lowerRoman')
  for (const kind of ['f', 'e'] as const) { const tree = doc.tree(paths[kind]); for (const e of tree === undefined ? [] : elementsOf(tree)) elements.set(`${kind}${e.attributes['w:id'] ?? ''}`, e) }
  let feet = 0
  if (elements.size > 0) for (const p of paragraphsIn(doc.body.blocks)) for (const piece of doc.inline(p).pieces) {
    if (piece.kind !== 'note' || piece.deleted !== undefined) continue
    const key = noteKey(piece.node), own = piece.node.attributes['w:customMarkFollows'] !== undefined
    if (key.startsWith('e')) ends.push(key)
    if (!numbers.has(key)) numbers.set(key, own ? '' : key.startsWith('e') ? numberText(ends.length, end) : numberText(++feet, first))
  }
  return { numbers, elements, ends, paths, separator: [...elements].find(([key, e]) => key.startsWith('f') && e.attributes['w:type'] === 'separator')?.[1] }
}

function gridOf(properties: Element): { readonly grid?: number } {
  const e = child(properties, 'w:docGrid'), type = e?.attributes['w:type'], pitch = lengthOf(e?.attributes['w:linePitch'])
  return pitch !== undefined && pitch > 0 && (type === 'lines' || type === 'linesAndChars' || type === 'snapToChars') ? { grid: pitch } : {}
}

class Layout {
  readonly doc: DocReader
  readonly memory: LayoutMemory
  readonly rules: LayoutRules
  readonly notes: Notes
  readonly #heights = new Map<string, number>()
  #seen: ReadonlyMap<BlockId, Whereabouts> = new Map()
  #count = '1'
  readonly #asked = new Map<string, string>()
  #bookmarks: ReadonlyMap<string, BlockId> | undefined
  constructor(doc: DocReader, memory: LayoutMemory) { this.doc = doc; this.memory = memory; this.rules = rulesOf(doc); this.notes = notesOf(doc) }
  work(path: string, { at, noteShown = '', grid }: { readonly at?: Whereabouts; readonly noteShown?: string; readonly grid?: number } = {}): LayoutWork {
    const ask = (key: string, value: string): string => { this.#asked.set(key, value); return value }
    return {
      doc: this.doc, memory: this.memory, noteNumbers: this.notes.numbers, noteShown, inside: noLayers, on: undefined, cell: false, path, grid, rules: this.rules, stack: stackOf,
      values: {
        at: (block) => at ?? this.#where(block, ask), pages: () => (at === undefined ? ask('#', this.#count) : this.#count),
        pageOf: (name) => { const id = this.#marks().get(name), page = id === undefined ? undefined : this.#seen.get(id)?.page ?? '1'; return page === undefined ? undefined : ask(`=${name}`, page) },
      },
    }
  }
  #where(block: BlockId | undefined, ask: (key: string, value: string) => string): Whereabouts {
    const found = block === undefined ? undefined : this.#seen.get(block), { page, section, sectionPages } = found ?? { page: '1', section: '1', sectionPages: '1' }
    ask(`@${block ?? ''}`, `${page}/${section}/${sectionPages}`)
    return { page, section, sectionPages }
  }
  #marks(): ReadonlyMap<string, BlockId> {
    if (this.#bookmarks !== undefined) return this.#bookmarks
    const out = new Map<string, BlockId>()
    for (const p of paragraphsIn(this.doc.body.blocks)) { const id = idOf(p); if (id !== undefined && this.doc.holds(p).bookmarks) for (const e of everyElement(p)) if (e.name === 'w:bookmarkStart') out.set(e.attributes['w:name'] ?? '', id) }
    return this.#bookmarks = out
  }
  learn(pages: readonly LaidPage[]): boolean {
    const seen = new Map<BlockId, Whereabouts>(), perSection = new Map<number, number>()
    for (const p of pages) perSection.set(p.section.number, (perSection.get(p.section.number) ?? 0) + 1)
    for (const p of pages) for (const r of p.regions) for (const c of r.columns) for (const { strip } of textsIn(c.filled.placed)) if (strip.block !== undefined && !seen.has(strip.block)) seen.set(strip.block, { page: p.label, section: String(p.section.number), sectionPages: String(perSection.get(p.section.number) ?? 1) })
    this.#seen = seen
    this.#count = String(pages.length)
    const now = [...this.#asked].some(([key, value]) => {
      const name = key.slice(1), id = this.doc.blocks.find((b) => b.id === name)?.id, at = id === undefined ? undefined : seen.get(id)
      return key === '#' ? value !== this.#count : key.startsWith('=') ? value !== (seen.get(this.#marks().get(name) ?? this.doc.body.id)?.page ?? '1') : at !== undefined && value !== `${at.page}/${at.section}/${at.sectionPages}`
    })
    this.#asked.clear()
    return now
  }
  note(key: string, width: number): Stack {
    const e = this.notes.elements.get(key), path = this.notes.paths[key.startsWith('e') ? 'e' : 'f']
    return stackOf(e === undefined ? [] : [...flowing(elementsOf(e))], width, this.work(path, { noteShown: this.notes.numbers.get(key) ?? '' }))
  }
  get separator(): number { const e = this.notes.separator; return e === undefined ? 12 : Math.max(6, stackOf([...flowing(elementsOf(e))], 400, this.work(this.notes.paths.f)).height) }
  #below(head: Stack, shape: PageShape): number {
    const { placed, height } = placedDown(head.strips), end = shape.header + height + head.after
    return Math.max(end, ...[...textsIn(placed)].flatMap(({ strip, y }) => strip.floats.map((f) => bottomOnPage(f, shape, [shape.header + y, shape.header + y + strip.height]))).filter((y) => y < shape.height / 2))
  }
  noteRoom(width: number): NoteRoom {
    return { heightOf: (notes) => { const feet = notes.filter((n) => n.startsWith('f')); return feet.length === 0 ? 0 : feet.reduce((sum, key) => { const name = `${key}/${width}`, known = this.#heights.get(name) ?? this.note(key, width).height; this.#heights.set(name, known); return sum + known }, this.separator) } }
  }
  edge(section: Section, kind: EdgeKind, shape: PageShape, page: { readonly first: boolean; readonly number: number; readonly label: Whereabouts }): Stack | undefined {
    const which = page.first && switchOf(section.properties, 'w:titlePg') === true ? 'first' : this.rules.even && page.number % 2 === 0 ? 'even' : 'default', path = edgePath(this.doc, section, kind, which), story = path === undefined ? undefined : this.doc.story(path)
    return story === undefined || path === undefined ? undefined : stackOf([...flowing(story.blocks)], shape.width - shape.left - shape.right, this.work(path, { at: page.label }))
  }
  pages(): readonly LaidPage[] {
    return paginate({
      doc: this.doc,
      stackFor: (section, width) => {
        const own = stackOf(this.doc.blocks.slice(section.from, section.to).map((b) => b.element), width, this.work(this.doc.main, gridOf(section.properties))), { ends } = this.notes
        return section !== this.doc.sections.at(-1) || ends.length === 0 ? own : { ...own, strips: [...own.strips, ...ends.flatMap((key, i) => this.note(key, width).strips.map((s, n) => (i === 0 && n === 0 ? { ...s, before: 18 } : s)))] }
      },
      edges: (section, shape, first, number) => {
        const label = { page: String(number), section: String(section.number), sectionPages: this.#count }, page = { first, number, label }, head = this.edge(section, 'header', shape, page), foot = this.edge(section, 'footer', shape, page)?.height ?? 0
        return { top: shape.top < 0 ? -shape.top : Math.max(shape.top, head === undefined ? 0 : this.#below(head, shape)), bottom: shape.height - (shape.bottom < 0 ? -shape.bottom : Math.max(shape.bottom, foot === 0 ? 0 : shape.footer + foot)) }
      },
      notes: (width) => this.noteRoom(width),
    })
  }
  parts(page: LaidPage): PageParts {
    const { section, shape, regions, number, label, first, empty } = page, body: PlacedStrip[] = [], notes: PlacedStrip[] = [], edges: PlacedStrip[] = [], rules: { readonly x: number; readonly y: number }[] = []
    const moved = (placed: readonly PlacedStrip[], x: number, y: number): readonly PlacedStrip[] => placed.map((p) => ({ strip: p.strip, x: p.x + x, y: p.y + y }))
    let base = page.bottom
    for (const region of regions.toReversed()) {
      let used = 0
      for (const { x, width, filled } of region.columns) {
        body.push(...moved(filled.placed, x, region.top))
        const keys = filled.notes.filter((n) => n.startsWith('f')), height = this.noteRoom(width).heightOf(keys)
        if (keys.length === 0) continue
        let y = base - height + this.separator
        rules.push({ x, y: base - height + this.separator / 2 })
        for (const key of keys) { const stack = this.note(key, width); notes.push(...moved(placedDown(stack.strips).placed, x, y)); y += stack.height }
        used = Math.max(used, height)
      }
      base -= used
    }
    if (empty && regions.length === 0) return { body, notes, edges, rules }
    const where = { first, number, label: this.#seen.size === 0 ? { page: label, section: String(section.number), sectionPages: this.#count } : { page: label, section: String(section.number), sectionPages: [...this.#seen.values()].find((s) => s.section === String(section.number))?.sectionPages ?? '1' } }
    const head = this.edge(section, 'header', shape, where), foot = this.edge(section, 'footer', shape, where)
    if (head !== undefined) edges.push(...moved(placedDown(head.strips).placed, shape.left, shape.header))
    if (foot !== undefined) edges.push(...moved(placedDown(foot.strips).placed, shape.left, shape.height - shape.footer - foot.height))
    return { body, notes, edges, rules }
  }
}

export function documentPages(doc: DocReader, fonts: FontBook, before?: DocumentPages): DocumentPages {
  const memory = before?.memory.cache.fonts === fonts ? before.memory : newMemory(fonts), layout = new Layout(doc, memory)
  let pages = layout.pages()
  for (let again = 0; layout.learn(pages) && again < 3; again++) pages = layout.pages()
  const parts = new Map<number, PageParts>(), drawn = new Map<number, PageDrawing>()
  const partsOf = (index: number): PageParts | undefined => {
    const page = pages[index], known = parts.get(index)
    if (page === undefined || known !== undefined) return known
    const made = layout.parts(page)
    parts.set(index, made)
    return made
  }
  const places = new TextPlaces(() => pages.map((_, i) => partsOf(i)?.body ?? []), () => pages.map((_, i) => { const p = partsOf(i); return p === undefined ? [] : [...p.edges, ...p.notes] }))
  return {
    count: pages.length, memory, parts: partsOf, media: doc.media,
    page: (index) => {
      const page = pages[index], made = partsOf(index), known = drawn.get(index)
      if (page === undefined || made === undefined || known !== undefined) return known
      const old = memory.drawn.get(index), kept = old !== undefined && sameParts(old.parts, made) ? old.drawing : undefined, { shape, label } = page
      const next: PageDrawing = kept !== undefined && kept.width === shape.width && kept.height === shape.height && kept.title === `Page ${label}` ? kept : { title: `Page ${label}`, width: shape.width, height: shape.height, instructions: drawParts(doc, page, made), notExact: [...notExactIn(made), ...page.limits] }
      drawn.set(index, next)
      memory.drawn.keep(index, { parts: made, drawing: next })
      return next
    },
    pageOf: places.pageOf, numberOf: (block) => { const at = places.pageOf(block); return at === undefined ? undefined : pages[at]?.label }, placeAt: places.placeAt, caretAt: places.caretAt, framesOf: places.framesOf,
  }
}
