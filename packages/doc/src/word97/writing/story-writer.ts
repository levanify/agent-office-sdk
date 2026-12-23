import { attribute, child, element, elementsOf, textOf, type Element } from '@office/ooxml'
import { columnWidths, TableLook } from '../../layout/table-look.ts'
import { flowing, rowsOf } from '../../model/flow.ts'
import { noLayers } from '../../model/formatting.ts'
import { layeredParagraph } from '../../model/paragraph-format.ts'
import { withStyleToggles } from '../../model/run-format.ts'
import type { StyleLayers } from '../../model/style-sheet.ts'
import { columnCount, isHiddenRow, seatsOf } from '../../model/table-grid.ts'
import { lengthOf, twips } from '../../model/tree.ts'
import { run as runNames } from '../codes.data.ts'
import { code, two, type Codes } from './bytes.ts'
import { layoutCodes, paragraphCodes } from './paragraph-codes.ts'
import { boxesIn, drawingLetters, oldDrawingLetters, type PictureOrWords } from './pictures-in-runs.ts'
import { depthCodes, innerCellCodes, mostCells, rowEndCodes, rowsDown, type PlacedCell } from './row-codes.ts'
import { formatCodes, runCodes, trackedCodes } from './run-codes.ts'
import type { SharedWriting } from './shared-writing.ts'
import { letters, StoryLetters } from './story-letters.ts'

interface Seated {
  readonly depth: number
  readonly room: number
  readonly inside: StyleLayers
}
interface Speaking {
  readonly style: string | undefined
  readonly inside: StyleLayers
  readonly change: Codes
}
const wrapping: ReadonlySet<string> = new Set([
  'w:smartTag',
  'w:customXml',
  'w:dir',
  'w:bdo',
  'w:sdtContent',
  'w:rubyBase',
])
const emptyParagraph = (): Element => element('w:p')
const isEmpty = (look: object): boolean => Object.keys(look).length === 0
const clean = (text: string): string => text.replaceAll(/[^\P{Cc}\t]/gu, ' ')

export class StoryWriter {
  readonly letters = new StoryLetters()
  readonly #shared: SharedWriting
  readonly #path: string
  readonly #name: string
  constructor(shared: SharedWriting, path: string, name: string) {
    this.#shared = shared
    this.#path = path
    this.#name = name
  }
  get length(): number {
    return this.letters.length
  }
  blocks(children: readonly Element[], room: number): void {
    const all = this.#withBoxes(children)
    for (const block of all.at(-1)?.name === 'w:p' ? all : [...all, emptyParagraph()])
      this.#block(block, { depth: 0, room, inside: noLayers }, letters.paragraph)
  }
  #withBoxes(children: readonly Element[]): readonly Element[] {
    return [...flowing(children)].flatMap((block): readonly Element[] => {
      const boxes = block.name === 'w:p' ? boxesIn(block) : []
      if (boxes.length === 0) return [block]
      this.#shared.losses.add('the place of a text box, whose words now stand beside its paragraph', boxes.length)
      const words = boxes.flatMap((box) => this.#withBoxes(elementsOf(box)))
      return child(child(block, 'w:pPr'), 'w:sectPr') === undefined ? [block, ...words] : [...words, block]
    })
  }
  #block(block: Element, seated: Seated, end: number): void {
    if (block.name === 'w:tbl') this.#table(block, seated)
    else this.#paragraph(block, seated, end)
  }
  #paragraph(p: Element, { depth, inside }: Seated, end: number): void {
    const { names, lists, styles, formatting } = this.#shared,
      own = child(p, 'w:pPr'),
      style = formatting.styleOf(p),
      mark = child(own, 'w:rPr'),
      speaking = { style, inside, change: [] }
    this.#inline(elementsOf(p), speaking)
    const inserted = child(mark, 'w:ins') ?? child(mark, 'w:moveTo'),
      deleted = child(mark, 'w:del') ?? child(mark, 'w:moveFrom'),
      isCellEnd = end === letters.cell
    this.letters.endParagraph(
      isCellEnd && depth === 1 ? letters.cell : child(own, 'w:sectPr') !== undefined ? letters.page : letters.paragraph,
      [
        ...this.#look(mark, speaking),
        ...(inserted === undefined ? [] : trackedCodes('inserted', inserted, names)),
        ...(deleted === undefined ? [] : trackedCodes('deleted', deleted, names)),
      ],
      styles.of(style) ?? 0,
      [
        ...(isEmpty(inside.paragraph)
          ? []
          : layoutCodes(layeredParagraph(inside.paragraph, formatting.sheet.layers(style).paragraph))),
        ...paragraphCodes(own, names, lists),
        ...(depth === 0 ? [] : depthCodes(depth)),
        ...(isCellEnd ? innerCellCodes(depth) : []),
      ],
    )
  }
  #look(properties: Element | undefined, { style, inside, change }: Speaking): Codes {
    const { sheet } = this.#shared.formatting,
      { names } = this.#shared
    return [
      ...(isEmpty(inside.run) ? [] : formatCodes(withStyleToggles(inside.run, sheet.layers(style).run), names)),
      ...runCodes(properties, names),
      ...change,
    ]
  }
  #inline(children: readonly Element[], speaking: Speaking): void {
    for (const one of children) this.#one(one, speaking)
  }
  #one(one: Element, speaking: Speaking): void {
    const { losses, bookmarks, commented, names } = this.#shared,
      here = { story: this.#name, at: this.length },
      id = attribute(one, 'w:id') ?? ''
    if (wrapping.has(one.name)) {
      this.#inline(elementsOf(one), speaking)
      return
    }
    switch (one.name) {
      case 'w:r':
        this.#run(one, speaking)
        return
      case 'w:ins':
      case 'w:moveTo':
        this.#inline(elementsOf(one), {
          ...speaking,
          change: [...speaking.change, ...trackedCodes('inserted', one, names)],
        })
        return
      case 'w:del':
      case 'w:moveFrom':
        this.#inline(elementsOf(one), {
          ...speaking,
          change: [...speaking.change, ...trackedCodes('deleted', one, names)],
        })
        return
      case 'w:sdt':
        losses.add('a content control, whose words stay')
        this.#inline(elementsOf(child(one, 'w:sdtContent') ?? emptyParagraph()), speaking)
        return
      case 'w:hyperlink':
        this.#field(this.#linkCode(one), elementsOf(one), speaking)
        return
      case 'w:fldSimple':
        this.#field(attribute(one, 'w:instr') ?? '', elementsOf(one), speaking)
        return
      case 'w:bookmarkStart':
        bookmarks.begin(id, (attribute(one, 'w:name') ?? '').slice(0, 40), here)
        return
      case 'w:bookmarkEnd':
        bookmarks.end(id, here)
        return
      case 'w:commentRangeStart':
        commented.begin(id, id, here)
        return
      case 'w:commentRangeEnd':
        commented.end(id, here)
        return
      case 'm:oMath':
      case 'm:oMathPara':
        losses.add('the structure of an equation, whose signs stay as text')
        this.letters.run(clean(textOf(one)), this.#look(undefined, speaking))
    }
  }
  #linkCode(link: Element): string {
    const anchor = attribute(link, 'w:anchor'),
      target = this.#shared.parts.target(this.#path, attribute(link, 'r:id'))?.target
    return ` HYPERLINK${target === undefined ? '' : ` "${clean(target).replaceAll('"', '%22')}"`}${anchor === undefined ? '' : ` \\l "${clean(anchor).replaceAll('"', '')}"`} `
  }
  #field(instruction: string, children: readonly Element[], speaking: Speaking): void {
    const look = this.#look(undefined, speaking)
    this.letters.beginField(look)
    this.letters.fieldCode(clean(instruction), look)
    this.letters.separateField(look)
    this.#inline(children, speaking)
    this.letters.endField(look)
  }
  #run(run: Element, speaking: Speaking): void {
    const look = this.#look(child(run, 'w:rPr'), speaking)
    for (const one of elementsOf(run)) this.#letter(one, look, speaking)
  }
  #letter(one: Element, look: Codes, speaking: Speaking): void {
    const { letters: story } = this,
      { names, losses } = this.#shared
    switch (one.name) {
      case 'w:t':
      case 'w:delText':
        story.run(clean(textOf(one)), look)
        return
      case 'w:instrText':
      case 'w:delInstrText':
        story.fieldCode(clean(textOf(one)), look)
        return
      case 'w:tab':
      case 'w:ptab':
        story.run('\t', look)
        return
      case 'w:cr':
        story.run('\u000b', look)
        return
      case 'w:br': {
        const kind = attribute(one, 'w:type')
        story.run(
          String.fromCharCode(kind === 'page' ? letters.page : kind === 'column' ? letters.column : letters.line),
          look,
        )
        return
      }
      case 'w:noBreakHyphen':
        story.run('\u001e', look)
        return
      case 'w:softHyphen':
        story.run('\u001f', look)
        return
      case 'w:sym': {
        const letter = Number.parseInt(attribute(one, 'w:char') ?? '20', 16)
        story.letter(letters.symbol, [
          ...look,
          ...code(runNames.symbol, ...two(names.fonts.of(attribute(one, 'w:font') ?? 'Symbol')), ...two(letter)),
        ])
        return
      }
      case 'w:fldChar': {
        const kind = attribute(one, 'w:fldCharType')
        if (child(one, 'w:ffData') !== undefined) losses.add('the settings of a form field')
        if (kind === 'begin') story.beginField(look)
        else if (kind === 'separate') story.separateField(look)
        else if (kind === 'end') story.endField(look)
        return
      }
      case 'w:footnoteReference':
      case 'w:endnoteReference':
        this.#note(one, look)
        return
      case 'w:footnoteRef':
      case 'w:endnoteRef':
        story.letter(letters.note, look)
        return
      case 'w:annotationRef':
        story.letter(letters.comment, look)
        return
      case 'w:commentReference':
        if (this.#name !== 'text') return
        this.#shared.comment({ at: story.length, id: attribute(one, 'w:id') ?? '' })
        story.letter(letters.comment, look)
        return
      case 'w:drawing':
        this.#pictures(drawingLetters(this.#shared, this.#path, one), look)
        return
      case 'w:pict':
      case 'w:object':
        this.#pictures(oldDrawingLetters(this.#shared, this.#path, one), look)
        return
      case 'mc:AlternateContent': {
        const chosen = child(one, 'mc:Choice') ?? child(one, 'mc:Fallback')
        for (const inside of chosen === undefined ? [] : elementsOf(chosen)) this.#letter(inside, look, speaking)
        return
      }
      case 'w:ruby':
        losses.add('the reading aid above a word')
        this.#inline(elementsOf(child(one, 'w:rubyBase') ?? emptyParagraph()), speaking)
    }
  }
  #note(reference: Element, look: Codes): void {
    const custom = attribute(reference, 'w:customMarkFollows'),
      isCustom = custom !== undefined && custom !== '0' && custom !== 'false',
      kind = reference.name === 'w:footnoteReference' ? 'footnote' : 'endnote'
    if (this.#name !== 'text') return
    this.#shared.note(kind, { at: this.length, custom: isCustom, id: attribute(reference, 'w:id') ?? '' })
    if (!isCustom) this.letters.letter(letters.note, look)
  }
  #pictures(all: readonly PictureOrWords[], look: Codes): void {
    for (const one of all)
      if ('words' in one) this.letters.run(clean(one.words), look)
      else
        this.letters.letter(letters.picture, [...look, ...code(runNames.picture, ...two(one.at), ...two(one.at >> 16))])
  }
  #table(table: Element, { depth: outer, room }: Seated): void {
    const { formatting, losses } = this.#shared,
      rows = rowsOf(table),
      seats = rows.map(seatsOf),
      count = columnCount(table),
      widths = columnWidths(table, count, room, seats),
      edges = widths.reduce<readonly number[]>((all, width) => [...all, (all.at(-1) ?? 0) + width], [0]),
      look = new TableLook(table, { rows: rows.length, columns: count }, { doc: { formatting } }),
      indent = child(child(table, 'w:tblPr'), 'w:tblInd'),
      left =
        twips(attribute(indent, 'w:type') === 'pct' ? 0 : (lengthOf(attribute(indent, 'w:w')) ?? 0)) -
        (outer === 0 ? twips(look.margin.left) : 0),
      depth = outer + 1
    rows.forEach((row, at) => {
      if (isHiddenRow(row)) {
        losses.add('a hidden table row')
        return
      }
      const own = seats[at] ?? []
      if (own.length > mostCells) losses.add(`table cells after number ${mostCells}`, own.length - mostCells)
      const cells = own.slice(0, mostCells).map((seat): PlacedCell => {
        const edge = (column: number): number => left + twips(edges[Math.min(column, count)] ?? 0)
        return {
          seat,
          look: look.cell(seat, rowsDown(seats, seat)),
          from: edge(seat.column),
          to: edge(seat.column + seat.wide),
        }
      })
      if (cells.length === 0) return
      for (const cell of cells) this.#cell(cell, depth)
      this.letters.endParagraph(depth === 1 ? letters.cell : letters.paragraph, [], 0, [
        ...depthCodes(depth),
        ...rowEndCodes({ row, table, cells, depth }),
      ])
    })
  }
  #cell({ seat, look, from, to }: PlacedCell, depth: number): void {
    const all = this.#withBoxes(elementsOf(seat.cell)),
      blocks = all.at(-1)?.name === 'w:p' ? all : [...all, emptyParagraph()],
      room = Math.max(12, (to - from) / 20 - look.margin.left - look.margin.right)
    blocks.forEach((block, i) => {
      this.#block(
        block,
        { depth, room, inside: look.inside },
        i === blocks.length - 1 ? letters.cell : letters.paragraph,
      )
    })
  }
}
