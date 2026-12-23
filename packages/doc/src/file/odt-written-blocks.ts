import { element, type Element, type Node } from '@office/ooxml'
import type { Formatting } from '../model/formatting.ts'
import type { RunFormat } from '../model/run-format.ts'
import type { OdtLook } from './odt-looks.ts'
import { OdtListWriter, type OdtListItem } from './odt-written-lists.ts'
import { changedLook, edgeLook, paddingLook, paragraphLook, pt, textLook } from './odt-written-looks.ts'
import {
  properties,
  tabsOf,
  type NamedLook,
  type OdtAutomaticStyles,
  type OdtNamedStyles,
} from './odt-written-styles.ts'
import type { StoryBlock, StoryCell, StoryParagraph, StoryPicture, StoryPiece, StoryTable } from './story-parts.ts'

export interface OdtBlockHost {
  readonly formatting: Formatting
  readonly named: OdtNamedStyles
  readonly automatic: OdtAutomaticStyles
  readonly prefix: string
  readonly note: (text: string) => void
  readonly picture: (picture: StoryPicture) => string
}
const look = (name: string, attributes: Readonly<Record<string, string>>): readonly Element[] =>
  Object.keys(attributes).length === 0 ? [] : [element(name, attributes)]

export class OdtBlockWriter {
  readonly lists: OdtListWriter
  readonly #host: OdtBlockHost
  readonly #looks = new Map<RunFormat, OdtLook>()
  #notes = 0
  #tables = 0
  #pictures = 0
  constructor(host: OdtBlockHost) {
    this.#host = host
    this.lists = new OdtListWriter(host.formatting, host.prefix, host.note)
  }
  write(blocks: readonly StoryBlock[], isInTable = false): readonly Element[] {
    const out: Element[] = []
    let items: OdtListItem[] = []
    const close = (): void => {
      if (items.length > 0) out.push(this.lists.list(items))
      items = []
    }
    for (const block of blocks) {
      const label = block.kind === 'paragraph' ? block.label : undefined
      if (block.kind === 'paragraph' && label !== undefined) {
        if (items[0] !== undefined && items[0].label.list !== label.list) close()
        items.push({ label, content: this.#paragraph(block, isInTable) })
        continue
      }
      close()
      out.push(block.kind === 'table' ? this.#table(block, isInTable) : this.#paragraph(block, isInTable))
    }
    close()
    return out
  }
  #paragraph(p: StoryParagraph, isInTable: boolean): Element {
    const { named, automatic } = this.#host,
      style = named.use(p.style?.id),
      startsPage = p.startsPage && !isInTable,
      under = paragraphLook(this.#indentedBy(p, style), style.paragraph.pageBreakBefore)
    const sameTabs = JSON.stringify(p.format.tabs) === JSON.stringify(style.paragraph.tabs)
    const base = this.#look(p.look),
      name = automatic.use(
        'paragraph',
        style.name,
        properties(
          changedLook(paragraphLook(p.format, startsPage), under),
          changedLook(base, this.#look(style.text)),
          sameTabs ? undefined : tabsOf(p.format),
        ),
      ),
      outline = p.format.outline
    const marks = p.marks.map((mark) => element('text:bookmark', { 'text:name': mark }))
    return element(
      outline === undefined ? 'text:p' : 'text:h',
      { 'text:style-name': name, 'text:outline-level': outline === undefined ? undefined : outline + 1 },
      [...marks, ...this.#pieces(p.pieces, base)],
    )
  }
  #indentedBy({ label }: StoryParagraph, { paragraph }: NamedLook) {
    return label === undefined || paragraph.left !== 0 || paragraph.first !== 0
      ? paragraph
      : { ...paragraph, left: label.level.paragraph.left ?? 0, first: label.level.paragraph.first ?? 0 }
  }
  #look(format: RunFormat): OdtLook {
    const known = this.#looks.get(format)
    if (known !== undefined) return known
    const made = textLook(format)
    this.#looks.set(format, made)
    return made
  }
  #pieces(pieces: readonly StoryPiece[], base: OdtLook): readonly Node[] {
    const out: Node[] = []
    let link: string | undefined,
      linked: Node[] = [],
      isSpaced = true
    const close = (): void => {
      if (link !== undefined && linked.length > 0)
        out.push(element('text:a', { 'xlink:type': 'simple', 'xlink:href': link }, linked))
      link = undefined
      linked = []
    }
    for (const piece of pieces) {
      const next = piece.kind === 'text' || piece.kind === 'picture' ? piece.link : undefined
      if (next !== link) close()
      link = next
      let made: readonly Node[]
      if (piece.kind === 'text') {
        const { nodes, endsSpaced } = spaced(piece.text, isSpaced, piece === pieces.at(-1))
        isSpaced = endsSpaced
        made = this.#span(piece.look, base, nodes)
      } else {
        isSpaced = false
        made = this.#single(piece, base)
      }
      if (link === undefined) out.push(...made)
      else linked.push(...made)
    }
    close()
    return out
  }
  #span(format: RunFormat, base: OdtLook, nodes: readonly Node[]): readonly Node[] {
    const changes = changedLook(this.#look(format), base),
      name = this.#host.automatic.use('text', undefined, look('style:text-properties', changes))
    return name === undefined ? nodes : [element('text:span', { 'text:style-name': name }, nodes)]
  }
  #single(piece: Exclude<StoryPiece, { readonly kind: 'text' }>, base: OdtLook): readonly Node[] {
    switch (piece.kind) {
      case 'picture':
        return [this.#picture(piece)]
      case 'page':
      case 'pages': {
        const field =
          piece.kind === 'page'
            ? element('text:page-number', { 'text:select-page': 'current' }, [piece.text])
            : element('text:page-count', {}, [piece.text])
        return this.#span(piece.look, base, [field])
      }
      case 'footnote':
      case 'endnote': {
        const number = ++this.#notes
        return [
          element('text:note', { 'text:id': `${this.#host.prefix}note${number}`, 'text:note-class': piece.kind }, [
            element('text:note-citation', {}, [String(number)]),
            element('text:note-body', {}, this.write(piece.blocks, true)),
          ]),
        ]
      }
    }
  }
  #picture(picture: StoryPicture): Element {
    return element(
      'draw:frame',
      {
        'draw:name': `${this.#host.prefix}Picture ${++this.#pictures}`,
        'text:anchor-type': 'as-char',
        'svg:width': pt(picture.width),
        'svg:height': pt(picture.height),
      },
      [
        element('draw:image', {
          'xlink:href': this.#host.picture(picture),
          'xlink:type': 'simple',
          'xlink:show': 'embed',
          'xlink:actuate': 'onLoad',
        }),
        ...(picture.description === '' ? [] : [element('svg:desc', {}, [picture.description])]),
      ],
    )
  }
  #table({ widths, rows, align, startsPage }: StoryTable, isInTable: boolean): Element {
    const { automatic, prefix } = this.#host,
      total = widths.reduce((a, b) => a + b, 0),
      name = `${prefix}Table${++this.#tables}`
    const style = automatic.use('table', undefined, [
      element('style:table-properties', {
        'style:width': pt(total),
        'table:align': align,
        'fo:break-before': startsPage && !isInTable ? 'page' : undefined,
      }),
    ])
    const columns = widths.map((width) =>
      element('table:table-column', {
        'table:style-name': automatic.use('table-column', undefined, [
          element('style:table-column-properties', { 'style:column-width': pt(width) }),
        ]),
      }),
    )
    const covered: number[] = widths.map(() => 0)
    const made = rows.map((row) => {
      const cells: Element[] = []
      for (let column = 0; column < widths.length;) {
        const cell = row.cells.find((c) => c.column === column),
          under = covered[column] ?? 0
        if (cell === undefined || under > 0) {
          cells.push(
            under > 0 ? element('table:covered-table-cell') : element('table:table-cell', {}, [element('text:p')]),
          )
          covered[column] = Math.max(0, under - 1)
          column++
          continue
        }
        const wide = Math.min(cell.wide, widths.length - column)
        cells.push(
          this.#cell(cell, wide),
          ...Array.from({ length: wide - 1 }, () => element('table:covered-table-cell')),
        )
        for (let i = 0; i < wide; i++) covered[column + i] = cell.tall - 1
        column += wide
      }
      const height =
        row.height === undefined || row.height <= 0
          ? {}
          : { [row.exact ? 'style:row-height' : 'style:min-row-height']: pt(row.height) }
      return element(
        'table:table-row',
        { 'table:style-name': automatic.use('table-row', undefined, look('style:table-row-properties', height)) },
        cells,
      )
    })
    const body = rows.findIndex((row) => !row.heading),
      heads = body < 0 ? 0 : body
    return element('table:table', { 'table:name': name, 'table:style-name': style }, [
      ...columns,
      ...(heads === 0 ? [] : [element('table:table-header-rows', {}, made.slice(0, heads))]),
      ...made.slice(heads),
    ])
  }
  #cell(cell: StoryCell, wide: number): Element {
    const content = this.write(cell.blocks, true),
      attributes = {
        'fo:background-color': cell.fill ?? 'transparent',
        'style:vertical-align': cell.stands,
        ...edgeLook(cell.lines),
        ...paddingLook(cell.padding),
      }
    return element(
      'table:table-cell',
      {
        'table:style-name': this.#host.automatic.use(
          'table-cell',
          undefined,
          look('style:table-cell-properties', attributes),
        ),
        'office:value-type': 'string',
        'table:number-columns-spanned': wide === 1 ? undefined : wide,
        'table:number-rows-spanned': cell.tall === 1 ? undefined : cell.tall,
      },
      content.length === 0 ? [element('text:p')] : content,
    )
  }
}
function spaced(
  text: string,
  isSpaced: boolean,
  isLast: boolean,
): { readonly nodes: readonly Node[]; readonly endsSpaced: boolean } {
  const nodes: Node[] = []
  const words = text.replaceAll(/[^\P{Cc}\t\n]/gu, '').match(/\t|\n| +|[^\t\n ]+/g) ?? []
  let before = isSpaced
  for (const [i, word] of words.entries()) {
    if (word === '\t') nodes.push(element('text:tab'))
    else if (word === '\n') nodes.push(element('text:line-break'))
    else if (word.startsWith(' ')) {
      const kept = before || (isLast && i === words.length - 1) ? 0 : 1
      if (kept === 1) nodes.push(' ')
      if (word.length > kept) nodes.push(element('text:s', { 'text:c': word.length - kept }))
    } else nodes.push(word)
    before = /[\t\n ]/.test(word)
  }
  return { nodes, endsSpaced: before }
}
