import { placeFrom, type RawEdit } from '@office/core'
import type { Frame } from '@office/draw'
import {
  Writer,
  WritingPointer,
  besideWords,
  copiedCellsIn,
  samePlace,
  tableInHtml,
  type Clip,
  type Erasing,
  type Point,
  type Spot,
  type Stretch,
  type Words,
  type WritingHost,
  type TypedWords,
  type WrittenText,
} from '@office/draw/editor'
import type { TextStyleInput } from '../model/style-input.ts'
import { readBlockId } from '../model/ids.ts'
import { copiedHtml } from './copy-html.ts'
import type { DocView } from './doc-view.ts'
import { frameOnDesk, pointOnPage } from './desk.ts'
import { lostWords } from './linked-words.ts'
import type { TextLook } from './look.ts'
import type { Typing } from './page-source.ts'
import { cellsToPaste } from './pasted-cells.ts'
import { pasted } from './pasting.ts'
import type { Flow } from './paragraph-order.ts'
import { deleteBlocks, insertTableRows, setList, setText, setTextStyle } from './raw-edits.ts'
import { childrenBeside, parted, replaced, spotAfter, textIn, type Made } from './stretch-edits.ts'
import { cellBeside, tableAround } from './table-places.ts'

interface NextStyle {
  readonly style: TextStyleInput
  readonly look: Partial<TextLook>
  readonly at: Spot
}
const placeOfSpot = ({
  block,
  at,
  endOfLine,
}: Spot): { readonly block: ReturnType<typeof blockOf>; readonly offset: number; readonly endOfLine?: true } => ({
  block: blockOf(block),
  offset: at,
  ...(endOfLine === true ? { endOfLine } : {}),
})
function blockOf(text: string): NonNullable<ReturnType<typeof readBlockId>> {
  const id = readBlockId(text)
  if (id === undefined) throw new Error('A caret stands in a paragraph')
  return id
}
const starts: ReadonlyMap<string, 'bullet' | { readonly numbers: string }> = new Map<
  string,
  'bullet' | { readonly numbers: string }
>([
  ['- ', 'bullet'],
  ['* ', 'bullet'],
  ['1. ', { numbers: '1.' }],
  ['1) ', { numbers: '1)' }],
  ['a. ', { numbers: 'a.' }],
])

export class DocWriting implements WritingHost {
  readonly writer: Writer
  readonly pointer: WritingPointer
  readonly #view: DocView
  #near = 0
  #next: NextStyle | undefined
  #typing: { readonly draft: Writer['draft']; readonly next: NextStyle | undefined; readonly made: Typing } | undefined
  #edges = false
  #within: Flow | undefined
  constructor(view: DocView, at: Spot) {
    this.#view = view
    this.writer = new Writer(this, at)
    this.pointer = new WritingPointer(this.writer)
  }
  get near(): number {
    return this.#near
  }
  get flow(): Flow | undefined {
    return this.#view.flowOf(this.writer.state.head.block)
  }
  get #styled(): NextStyle | undefined {
    const next = this.#next
    return next !== undefined && (this.writer.draft !== undefined || samePlace(next.at, this.writer.state.head))
      ? next
      : undefined
  }
  get nextLook(): Partial<TextLook> | undefined {
    return this.#styled?.look
  }
  get typing(): Typing | undefined {
    const { draft } = this.writer,
      next = this.#styled,
      known = this.#typing,
      block = readBlockId(draft?.block)
    if (draft === undefined || block === undefined) return undefined
    if (known?.draft === draft && known.next === next) return known.made
    const made = {
      block,
      from: draft.from,
      to: draft.to,
      text: draft.text,
      ...(next === undefined || draft.text === '' ? {} : { style: next.style }),
    }
    this.#typing = { draft, next, made }
    return made
  }
  readonly #text: WrittenText = {
    textOf: (block) => {
      const id = readBlockId(block),
        p = id === undefined ? undefined : this.#view.doc.find(id)
      return p?.name === 'w:p' ? this.#view.doc.inline(p).text : undefined
    },
    beside: (block, by) => {
      const flow = this.#view.flowOf(block),
        at = flow?.at.get(block)
      return at === undefined ? undefined : flow?.ids[at + by]
    },
    ends: (block) => {
      const ids = this.#view.flowOf(block)?.ids ?? []
      return { first: ids[0] ?? block, last: ids.at(-1) ?? block }
    },
    order: (a, b) => {
      const flow = this.#view.flowOf(a)
      return (flow?.at.get(a) ?? 0) - (flow?.at.get(b) ?? 0)
    },
    rightToLeft: (block) => {
      const id = readBlockId(block),
        p = id === undefined ? undefined : this.#view.doc.find(id)
      return p?.name === 'w:p' && this.#view.doc.formatting.paragraph(p).rightToLeft
    },
    caretOf: (spot) => {
      const caret = this.#view.pages.caretAt(placeOfSpot(spot), this.#near)
      return caret === undefined ? undefined : { page: caret.page, x: caret.x, y: caret.top, height: caret.height }
    },
    spotAt: (point) => this.#spotAt(point),
    framesOf: (from, to) => this.#view.pages.framesOf(placeOfSpot(from), placeOfSpot(to)),
    lineOf: (spot) => this.#view.pages.lineOf(placeOfSpot(spot), this.#near) ?? { from: spot.at, to: spot.at },
    upright: (from, x, by, how) => {
      const { height, scale } = this.#view.desk ?? { height: 600, scale: 1 },
        there = this.#view.pages.upright(placeOfSpot(from), x, by, {
          page: this.#near,
          ...(how === 'screen' ? { screen: (height * 0.85) / scale } : {}),
        })
      return there === undefined
        ? undefined
        : { block: there.block, at: there.offset, ...(there.endOfLine === true ? { endOfLine: true } : {}) }
    },
  }
  readonly text = (): WrittenText => this.#text
  #spotAt({ page, x, y }: Point): Spot | undefined {
    const { pages } = this.#view,
      found = pages.placeAt(page, x, y),
      spot =
        found === undefined
          ? undefined
          : { block: found.block, at: found.offset, ...(found.endOfLine === true ? { endOfLine: true as const } : {}) }
    const within =
        this.writer.state.pulling === undefined ? this.#within : this.#view.flowOf(this.writer.state.anchor.block),
      mayEdges = this.#edges || this.flow?.where === 'edge'
    const fits = (block: string): boolean =>
      within === undefined ? mayEdges || this.#view.flowOf(block)?.where !== 'edge' : within.at.has(block)
    if (spot === undefined || fits(spot.block)) {
      if (spot !== undefined) this.#near = page
      return spot
    }
    const far = (top: number, height: number): number => (y < top ? top - y : Math.max(0, y - top - height)),
      [line] = pages
        .linesOn(page)
        .filter((l) => fits(l.block))
        .toSorted((a, b) => far(a.top, a.height) - far(b.top, b.height)),
      there = line === undefined ? undefined : pages.placeAt(page, x, line.top + line.height / 2)
    if (there === undefined || !fits(there.block)) return undefined
    this.#near = page
    return { block: there.block, at: there.offset }
  }
  readonly down = (event: Parameters<WritingPointer['down']>[0]): void => {
    this.#edges = event.detail >= 2
    this.#within = event.shiftKey ? this.flow : undefined
    this.pointer.down(event)
    this.#edges = false
    this.#within = undefined
  }
  readonly mayWrite = (): boolean => this.#view.canEdit
  readonly pointOf = (event: { readonly clientX: number; readonly clientY: number }): Point | undefined => {
    const { live } = this.#view
    return live === undefined ? undefined : pointOnPage(live, this.#view.inScroller(event))
  }
  readonly onScreen = (page: number, frame: Frame): Frame | undefined => {
    const { desk } = this.#view,
      at = desk === undefined ? undefined : frameOnDesk(desk, page, frame)
    return at === undefined || desk === undefined ? undefined : { ...at, x: at.x - desk.x, y: at.y - desk.y }
  }
  readonly scroller = (): HTMLElement | undefined => this.#view.scrollRoom
  readonly reveal = (spot: Spot): void => {
    this.#view.reveal(spot)
  }
  readonly begins = (block: string): void => {
    this.#view.drafts.begins(block)
  }
  readonly ends = (): void => {
    this.#view.drafts.ends()
  }
  get cardAt(): { readonly x: number; readonly y: number } | undefined {
    const { desk } = this.#view,
      { mark } = this.writer
    return desk === undefined || mark === undefined
      ? undefined
      : besideWords({ x: mark.x, top: mark.y, bottom: mark.y + mark.height }, desk)
  }
  readonly waits = (): boolean => this.#view.drafts.overLink !== undefined
  readonly fitted = (): void => {
    this.#view.drafts.fitted()
  }
  #save(
    over: Stretch,
    { edits, after }: Made,
    says: string,
    text: string,
    typed: TypedWords = { over, text },
  ): Spot | undefined {
    if (edits.length > 0 && !this.#view.drafts.send({ over, text, typed, says, edits })) return undefined
    return spotAfter(this.#view.doc, this.#view.flowOf(after.block), after)
  }
  readonly write = (over: Stretch, text: string, typed: TypedWords): Spot | undefined => {
    const said = text.replace(/\r\n?/g, '\n'),
      { doc } = this.#view,
      flow = this.#view.flowOf(over.from.block),
      next = this.#styled
    this.#next = undefined
    if (flow === undefined) return undefined
    const list = starts.get(said)
    if (
      list !== undefined &&
      over.from.at === 0 &&
      over.to.at === 0 &&
      over.from.block === over.to.block &&
      textIn(doc, over.from.block) === '' &&
      this.#view.look.paragraph.list === undefined
    )
      return this.#save(
        over,
        { edits: [setList([over.from.block], { list })], after: { block: over.from.block, by: 0, at: 0 } },
        'Start a list',
        said,
      )
    const made = replaced(doc, flow, over, said),
      { after } = made,
      styled: readonly RawEdit[] =
        next === undefined || said === '' || said.includes('\n')
          ? []
          : [setTextStyle(after.block, next.style, { from: after.at - said.length, to: after.at })]
    return this.#save(over, { edits: [...made.edits, ...styled], after }, said === '' ? 'Delete text' : 'Type', said, {
      ...typed,
      text: typed.text.replace(/\r\n?/g, '\n'),
    })
  }
  readonly enter = (over: Stretch): Spot | undefined => {
    const { doc, look } = this.#view,
      flow = this.#view.flowOf(over.from.block),
      { block, at } = over.from
    if (flow === undefined) return undefined
    if (samePlace(over.from, over.to) && look.paragraph.list !== undefined && textIn(doc, block) === '') {
      const edits = [
        setList([block], look.paragraph.level > 1 ? { level: look.paragraph.level - 1 } : { list: 'none' }),
      ]
      return this.#save(over, { edits, after: { block, by: 0, at } }, 'End the list', '')
    }
    return this.#save(over, parted(doc, flow, over), 'New paragraph', '')
  }
  readonly tab = (back: boolean): boolean => {
    const { look, doc } = this.#view,
      { table } = look
    if (table !== undefined) {
      const next = cellBeside(doc, table, back ? -1 : 1)
      if (next !== undefined) this.chooseInside(next)
      else if (!back && this.#view.edit([insertTableRows(table.table, table.rows + 1)], 'Insert a row')) {
        const now = tableAround(doc, this.writer.over),
          made = now === undefined ? undefined : cellBeside(doc, now, 1)
        if (made !== undefined) this.chooseInside(made)
      }
      return true
    }
    if (look.paragraph.list !== undefined && (!this.writer.nothingChosen || this.writer.state.head.at === 0)) {
      this.#view.level(back ? -1 : 1)
      return true
    }
    if (back) {
      this.#view.level(-1)
      return true
    }
    this.writer.write('\t')
    return true
  }
  readonly chooseInside = (cell: Parameters<DocView['doc']['paragraphsOf']>[0]): void => {
    const all = cell.children.flatMap((c) =>
        typeof c === 'string' || (c.name !== 'w:p' && c.name !== 'w:tbl') ? [] : this.#view.doc.paragraphsOf(c),
      ),
      first = all[0]?.attributes['k'],
      last = all.at(-1)?.attributes['k']
    if (first === undefined || last === undefined) return
    this.writer.choose({ block: first, at: 0 }, { block: last, at: textIn(this.#view.doc, last).length })
    this.reveal({ block: last, at: 0 })
  }
  readonly erase = (what: Erasing): boolean => {
    const { look, doc, flow } = { look: this.#view.look, doc: this.#view.doc, flow: this.flow },
      { head } = this.writer.state,
      back = what.endsWith('Before')
    if (!this.writer.nothingChosen) {
      if (look.table?.many !== true) return false
      this.#view.emptyCells()
      return true
    }
    if (!back || head.at !== 0 || flow === undefined) return false
    if (look.paragraph.list !== undefined)
      return this.#view.edit([setList([head.block], { list: 'none' })], 'Remove the list')
    const before = flow.ids[(flow.at.get(head.block) ?? 0) - 1],
      beside = childrenBeside(doc, head.block),
      at = beside.indexOf(head.block)
    if (before === undefined || at === 0 || beside[at - 1] === before) return at === 0 && before !== undefined
    if (textIn(doc, head.block) === '' && beside.length > 1 && beside[at + 1] !== undefined)
      this.#view.edit([deleteBlocks([head.block])], 'Delete a paragraph')
    this.writer.choose({ block: before, at: textIn(doc, before).length })
    return true
  }
  readonly lostIn = (block: string): readonly Words[] => lostWords(this.#view.doc, this.#view.links.all, block)
  readonly copied = (over: Stretch, text: string): Clip => ({
    text: text.replace(/\v/g, '\n').replaceAll('\uFFFC', ''),
    html: copiedHtml(
      { doc: this.#view.doc, lostIn: this.lostIn },
      this.#view.flowOf(over.from.block),
      over,
      this.#view.look.table,
    ),
  })
  readonly paste = (clip: Clip, files: readonly File[]): void => {
    const { over } = this.writer,
      flow = this.#view.flowOf(over.from.block)
    if (flow === undefined) return
    if (files.length > 0 && clip.html === '') {
      this.#view.putFiles(files)
      return
    }
    const cells = cellsToPaste(this.#view, copiedCellsIn(clip.html), tableInHtml(clip.html), over)
    if (cells !== undefined) {
      cells.begin()
      return
    }
    const made = pasted(this.#view.doc, flow, over, clip)
    if (made === undefined) {
      this.writer.write(clip.text.replace(/\r\n?/g, '\n').replace(/\n$/, ''))
      return
    }
    const spot = this.#save(over, made, 'Paste', clip.text)
    if (spot !== undefined) {
      this.writer.choose(spot)
      this.reveal(spot)
    }
  }
  readonly undo = (): void => {
    this.#view.turnBack('undo')
  }
  readonly redo = (): void => {
    this.#view.turnBack('redo')
  }
  readonly lost = (text: string): void => {
    this.#view.drafts.lost(text)
  }
  readonly changed = (): void => {
    this.#view.drafts.typed()
    const { draft } = this.writer
    if (
      draft !== undefined &&
      draft.composing === undefined &&
      draft.from === 0 &&
      draft.to === 0 &&
      starts.has(draft.text) &&
      textIn(this.#view.doc, draft.block) === ''
    )
      this.writer.settle()
    this.#view.writingChanged()
  }
  readonly restyle = (style: TextStyleInput, look: Partial<TextLook>, says: string): void => {
    this.writer.settle()
    if (!this.writer.nothingChosen) {
      this.#view.restyleChosen(style, says)
      return
    }
    const now = this.#styled
    this.#next = { style: { ...now?.style, ...style }, look: { ...now?.look, ...look }, at: this.writer.state.head }
    this.changed()
  }
  get hereSaid(): string | undefined {
    const { head } = this.writer.state,
      id = readBlockId(head.block)
    return id === undefined || this.#view.doc.find(id) === undefined
      ? undefined
      : placeFrom(`${this.#view.doc.placeOf(id)}/at_${head.at}`)
  }
  readonly clearWords = (): RawEdit | undefined => {
    const { over } = this.writer
    return over.from.block === over.to.block && over.from.at !== over.to.at
      ? setText(over.from.block, '', { from: over.from.at, to: over.to.at })
      : undefined
  }
}
