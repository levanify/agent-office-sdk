import { mayOpen } from '@office/draw'
import { child, childrenOf, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { flowing } from '../model/flow.ts'
import { noLayers } from '../model/formatting.ts'
import { fieldName, fieldWords, type Piece } from '../model/inline.ts'
import type { RunFormat } from '../model/run-format.ts'
import { edgePath, evenPages, type EdgeKind, type EdgePages } from '../model/section-changes.ts'
import type { StyleLayers } from '../model/style-sheet.ts'
import { emuPerPoint, idOf, lengthOf, switchOf, valueOf, wholeOf } from '../model/tree.ts'
import { pagesInTextNote, refersToUnknownPage } from './refresh-marks.ts'
import type {
  StoryBlock,
  StoryEdge,
  StoryNote,
  StoryParagraph,
  StoryPicture,
  StoryPiece,
  WrittenStory,
} from './story-parts.ts'
import { readStoryTable } from './story-table.ts'

const pictureTypes: ReadonlySet<string> = new Set(['image/png', 'image/jpeg', 'image/gif'])
const firstNamed = (e: Element, name: string): Element | undefined => {
  for (const inside of everyElement(e)) if (inside.name === name) return inside
  return undefined
}

export class StoryReader {
  readonly #doc: DocReader
  readonly #note: (text: string) => void
  readonly #numbered: (p: Element) => Element
  readonly #notes = new Map<string, ReadonlyMap<string, Element>>()
  constructor(doc: DocReader, note: (text: string) => void, numbered: (p: Element) => Element) {
    this.#doc = doc
    this.#numbered = numbered
    this.#note = note
  }
  read(): WrittenStory {
    const doc = this.#doc,
      [first, ...later] = doc.sections,
      starts = new Set<Element>()
    for (const section of later) {
      const block = doc.blocks[section.from]
      if (block !== undefined && !['continuous', 'nextColumn'].includes(valueOf(section.properties, 'w:type') ?? ''))
        starts.add(block.element)
    }
    const size = child(first?.properties, 'w:pgSz'),
      margin = child(first?.properties, 'w:pgMar'),
      at = (e: Element | undefined, name: string, usual: number): number =>
        Math.abs(lengthOf(e?.attributes[name]) ?? usual)
    if (later.length > 0) this.#note('Every section uses the page layout, header and footer of the first section.')
    if (doc.sections.some((s) => (wholeOf(child(s.properties, 'w:cols')?.attributes['w:num']) ?? 1) > 1))
      this.#note('Text columns were turned into one column.')
    const edge = (kind: EdgeKind, pages: EdgePages): readonly StoryBlock[] => {
      const path = first === undefined ? undefined : edgePath(doc, first, kind, pages),
        story = path === undefined ? undefined : doc.story(path)
      return story === undefined ? [] : this.#blocks(elementsOf(story.container), story.path)
    }
    const hasFirst = switchOf(first?.properties, 'w:titlePg') === true,
      hasEven = evenPages(doc)
    const edges = (kind: EdgeKind): StoryEdge => ({
      usual: edge(kind, 'default'),
      first: hasFirst ? edge(kind, 'first') : undefined,
      even: hasEven ? edge(kind, 'even') : undefined,
    })
    return {
      page: {
        width: at(size, 'w:w', 595.3),
        height: at(size, 'w:h', 841.9),
        top: at(margin, 'w:top', 72),
        right: at(margin, 'w:right', 72),
        bottom: at(margin, 'w:bottom', 72),
        left: at(margin, 'w:left', 72),
        header: at(margin, 'w:header', 36),
        footer: at(margin, 'w:footer', 36),
      },
      blocks: this.#blocks(elementsOf(doc.body.container), doc.main, noLayers, starts),
      header: edges('header'),
      footer: edges('footer'),
    }
  }
  #blocks(
    all: readonly Element[],
    path: string,
    inside: StyleLayers = noLayers,
    starts: ReadonlySet<Element> = new Set(),
    inNote = false,
  ): readonly StoryBlock[] {
    const out: StoryBlock[] = []
    let breaks = false
    for (const e of flowing(all)) {
      const startsPage = breaks || starts.has(e)
      breaks = false
      if (e.name === 'w:tbl') {
        const cell = (content: readonly Element[], layers: StyleLayers) =>
          this.#blocks(content, path, layers, new Set(), inNote)
        out.push(readStoryTable(e, startsPage, { doc: this.#doc, note: this.#note, blocks: cell }))
        continue
      }
      const parts = this.#paragraph(e, path, inside, startsPage, inNote),
        last = parts.at(-1)
      breaks = parts.length > 1 && last?.pieces.length === 0
      out.push(...(breaks ? parts.slice(0, -1) : parts))
    }
    return out
  }
  #paragraph(
    p: Element,
    path: string,
    inside: StyleLayers,
    starts: boolean,
    inNote: boolean,
  ): readonly StoryParagraph[] {
    const { formatting } = this.#doc,
      format = formatting.paragraph(p, inside),
      id = idOf(p),
      marks = this.#doc.holds(p).bookmarks
        ? [...everyElement(p)].flatMap((e) => (e.name === 'w:bookmarkStart' ? [e.attributes['w:name'] ?? ''] : []))
        : []
    const [first = [], ...later] = this.#pieces(this.#counted(p), path, inside, inNote)
    const whole: StoryParagraph = {
      kind: 'paragraph',
      format,
      look: formatting.run(undefined, p, inside),
      style: formatting.sheet.style(formatting.styleOf(p)),
      label: id === undefined ? undefined : this.#doc.label(id),
      marks: marks.filter((name) => name !== ''),
      startsPage: starts || format.pageBreakBefore,
      pieces: first,
    }
    return [whole, ...later.map((pieces) => ({ ...whole, label: undefined, marks: [], startsPage: true, pieces }))]
  }
  #counted(p: Element): Element {
    const counted = this.#numbered(p)
    if (refersToUnknownPage(counted)) this.#note(pagesInTextNote)
    return counted
  }
  #pieces(p: Element, path: string, inside: StyleLayers, inNote: boolean): readonly (readonly StoryPiece[])[] {
    const pages: StoryPiece[][] = [],
      fields = new Set<Element>()
    let out: StoryPiece[] = []
    pages.push(out)
    for (const piece of this.#doc.inline(p).pieces) {
      if (piece.deleted !== undefined || piece.kind === 'mark') continue
      const look = this.#doc.formatting.run(piece.run, p, inside),
        link = this.#link(piece, path),
        style = this.#styleOf(piece.run)
      if (look.hidden) {
        this.#note('Hidden text was left out.')
        continue
      }
      if (piece.kind === 'note') {
        const note = inNote ? undefined : this.#footnote(piece.node)
        if (note !== undefined) out.push(note)
        continue
      }
      if (piece.kind === 'object') {
        const text = this.#object(piece.node, path, link)
        if (typeof text !== 'string') out.push(text)
        else if (text !== '') out.push({ kind: 'text', text, look, style, link })
        continue
      }
      const counted = piece.field === undefined ? '' : fieldName(piece.field.code)
      if (piece.field !== undefined && (counted === 'PAGE' || counted === 'NUMPAGES')) {
        if (!fields.has(piece.field.start))
          out.push({ kind: counted === 'PAGE' ? 'page' : 'pages', text: piece.text, look, style })
        fields.add(piece.field.start)
        continue
      }
      if (piece.kind === 'page') {
        out = []
        pages.push(out)
        continue
      }
      if (piece.kind === 'column') {
        this.#note('Column breaks were left out.')
        continue
      }
      this.#simplified(look)
      if (piece.text !== '')
        out.push({ kind: 'text', text: piece.kind === 'line' ? '\n' : piece.text, look, style, link })
    }
    return pages
  }
  #styleOf(run: Element | undefined): string | undefined {
    const style = this.#doc.formatting.sheet.style(valueOf(child(run, 'w:rPr'), 'w:rStyle'))
    return style?.kind === 'character' && !style.standard ? style.id : undefined
  }
  #simplified(look: RunFormat): void {
    if (look.position !== 0 || look.stretch !== 1 || look.box !== undefined)
      this.#note('Raised, stretched and boxed text uses its plain shape.')
  }
  #link(piece: Piece, path: string): string | undefined {
    const own = piece.link,
      field = piece.field !== undefined && fieldName(piece.field.code) === 'HYPERLINK' ? piece.field : undefined
    const words = field === undefined ? [] : fieldWords(field.code),
      local = words.indexOf('\\l'),
      place = own?.attributes['w:anchor'] ?? (local < 0 ? undefined : words[local + 1]),
      target =
        own === undefined
          ? words[1]?.startsWith('\\') === true
            ? undefined
            : words[1]
          : this.#doc.relation(path, own.attributes['r:id'])?.target
    if (target !== undefined && mayOpen(target)) return target
    if (place !== undefined && target === undefined) return `#${place}`
    if (own !== undefined || field !== undefined) this.#note('Links that may not be opened were turned into text.')
    return undefined
  }
  #notesIn(path: string, kind: StoryNote['kind']): ReadonlyMap<string, Element> {
    const known = this.#notes.get(path)
    if (known !== undefined) return known
    const made = new Map(
      childrenOf(this.#doc.tree(path), `w:${kind}`).map((e) => [e.attributes['w:id'] ?? '', e] as const),
    )
    this.#notes.set(path, made)
    return made
  }
  #footnote(node: Element): StoryNote | undefined {
    const kind = node.name === 'w:endnoteReference' ? 'endnote' : 'footnote',
      path = this.#doc.related(kind === 'endnote' ? 'endnotes' : 'footnotes'),
      note = path === undefined ? undefined : this.#notesIn(path, kind).get(node.attributes['w:id'] ?? '')
    if (path === undefined || note === undefined) return undefined
    const blocks = this.#blocks(elementsOf(note), path, noLayers, new Set(), true),
      [first, ...rest] = blocks
    if (first?.kind !== 'paragraph') return { kind, blocks }
    const [start, ...others] = first.pieces
    if (start?.kind !== 'text' || !start.text.startsWith(' ')) return { kind, blocks }
    return { kind, blocks: [{ ...first, pieces: [{ ...start, text: start.text.slice(1) }, ...others] }, ...rest] }
  }
  #object(node: Element, path: string, link: string | undefined): StoryPicture | string {
    if (node.name.startsWith('m:')) {
      this.#note('Equations were turned into plain text.')
      return textOf(node)
    }
    const picture = firstNamed(node, 'pic:pic'),
      blip = picture === undefined ? undefined : firstNamed(picture, 'a:blip'),
      relation = this.#doc.relation(path, blip?.attributes['r:embed']),
      media = relation === undefined || relation.external ? undefined : this.#doc.media(relation.target)
    if (relation === undefined || media === undefined || !pictureTypes.has(media.type)) {
      this.#note(
        picture === undefined
          ? 'Charts, drawings and embedded objects were left out.'
          : 'Pictures other than PNG, JPEG and GIF were left out.',
      )
      return ''
    }
    const extent = firstNamed(node, 'wp:extent'),
      size = (name: string): number => Math.max(1, (wholeOf(extent?.attributes[name]) ?? 0) / emuPerPoint)
    if (firstNamed(node, 'wp:anchor') !== undefined) this.#note('Floating pictures were placed in their line of text.')
    if (firstNamed(node, 'a:srcRect') !== undefined) this.#note('Cropped pictures show their whole picture.')
    return {
      kind: 'picture',
      path: relation.target,
      type: media.type,
      bytes: media.bytes,
      width: size('cx'),
      height: size('cy'),
      description: firstNamed(node, 'wp:docPr')?.attributes['descr'] ?? '',
      link,
    }
  }
}
