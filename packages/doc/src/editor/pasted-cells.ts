import type { NotTaken } from '@office/core'
import type { Element } from '@office/ooxml'
import {
  addressOfCopied,
  plainMessage,
  samePlace,
  spanOfCopied,
  textBetween,
  type CopiedCells,
  type PasteWay,
  type PictureOfCells,
  type Spot,
  type Stretch,
} from '@office/draw/editor'
import { pictureOfCells, beginWith } from '@office/draw/editor/effect'
import type { BlockInput, CellInput, RunInput } from '../model/content-input.ts'
import { readBlockId } from '../model/ids.ts'
import { roomAt } from '../model/measures.ts'
import {
  besideMark,
  fitsATable,
  hasHeading,
  isBold,
  links,
  permission,
  widest,
  wordsIn,
  type CopiedGrid,
} from './copied-grid.ts'
import type { DocView } from './doc-view.ts'
import { pastedBlocks } from './pasting.ts'
import { deleteBlocks, insertBlocks, setTableCells, setText } from './raw-edits.ts'
import { spotAfter, textIn, type After, type Made } from './stretch-edits.ts'
import { areaAddress, tableAround, type InTable } from './table-places.ts'

type Home = { readonly kind: 'one' } | { readonly kind: 'cells'; readonly into: InTable } | { readonly kind: 'block' }
type There =
  | { readonly kind: 'one'; readonly over: Stretch }
  | { readonly kind: 'block'; readonly id: string; readonly last: string }
  | { readonly kind: 'cells'; readonly id: string }
interface Awaited {
  readonly after: After
  readonly links: ReadonlySet<string>
  readonly blocks: ReadonlySet<string>
  readonly rest: number
}
const mostLinked = 500,
  pixelsInAPoint = 2,
  atTheEnd = Number.MAX_SAFE_INTEGER
const says = 'Paste cells',
  named = { linked: 'linked cells', plain: 'plain text', picture: 'a picture' } as const

export class PastedCells {
  readonly #view: DocView
  readonly #from: CopiedCells
  readonly #grid: CopiedGrid
  readonly #over: Stretch
  readonly #home: Home
  readonly ways: readonly PasteWay[]
  #way: PasteWay | undefined
  #there: There | undefined
  #was = ''
  #linkedWords: readonly (readonly (string | undefined)[])[] = []
  #awaited: Awaited | undefined
  #spot: Spot
  constructor(view: DocView, from: CopiedCells, grid: CopiedGrid, over: Stretch) {
    const into = tableAround(view.doc, over),
      linked = grid.flat().filter(links).length
    this.#view = view
    this.#from = from
    this.#grid = grid
    this.#over = over
    this.#spot = view.writing.writer.state.head
    this.#home =
      grid.length === 1 && grid[0]?.length === 1
        ? { kind: 'one' }
        : into === undefined
          ? { kind: 'block' }
          : { kind: 'cells', into }
    this.ways = [
      ...(linked > 0 && linked <= mostLinked ? (['linked'] as const) : []),
      'plain',
      ...(this.#home.kind === 'block' ? (['picture'] as const) : []),
    ]
  }
  get way(): PasteWay | undefined {
    return this.#awaited === undefined ? this.#way : undefined
  }
  get isOneCell(): boolean {
    return this.#home.kind === 'one'
  }
  get isHere(): boolean {
    const { state, draft } = this.#view.writing.writer
    return (
      draft === undefined &&
      samePlace(state.head, this.#spot) &&
      samePlace(state.anchor, this.#awaited === undefined ? this.#spot : state.anchor)
    )
  }
  get at(): { readonly x: number; readonly y: number } | undefined {
    const {
      desk,
      writing: {
        writer: { mark },
      },
    } = this.#view
    return desk === undefined || mark === undefined ? undefined : besideMark(desk, mark)
  }

  readonly begin = (): void => {
    const [first = 'plain'] = this.ways,
      many = first === 'plain' && this.#grid.flat().some(links)
    if (this.#put(first) && many)
      this.#view.say(`Pasted without links, because a linked table has at most ${mostLinked} cells`)
  }
  readonly choose = (way: PasteWay): void => {
    const view = this.#view
    if (way === this.#way) return
    if (this.#content !== this.#was) {
      view.showPasted(undefined)
      view.say('This has changed since you pasted it, so it stays as it is. Paste again')
      return
    }
    if (way !== 'picture') {
      this.#put(way)
      return
    }
    view.say('Making a picture of the cells')
    beginWith(
      pictureOfCells(view.host, this.#from),
      (picture) => {
        if (view.pasted !== this) view.say('No picture was put in, because you went on meanwhile')
        else if (picture === undefined) view.say('Those cells are too many for one picture')
        else {
          view.say(undefined)
          this.#put('picture', { picture })
        }
      },
      () => {
        view.say('We could not make a picture of those cells. Try again')
      },
    )
  }
  readonly fileChanged = (): void => {
    const {
        writing: { writer },
      } = this.#view,
      awaited = this.#awaited
    if (awaited !== undefined && this.#hasArrived(awaited)) {
      this.#awaited = undefined
      this.#spot = this.#arrivedAt(awaited)
      writer.choose(this.#spot)
      this.#was = this.#content
      if (this.#way === 'linked') this.#linkedWords = this.#wordsNow
      this.#view.reveal(this.#spot)
      return
    }
    this.#spot = writer.state.head
  }

  #spotOf({ after }: Awaited): Spot {
    return spotAfter(this.#view.doc, this.#view.flowOf(after.block), after)
  }
  #hasArrived(awaited: Awaited): boolean {
    const { doc } = this.#view
    if (this.#way === 'linked')
      return doc.margin.links.some((l) => l.artifact === this.#from.file && !awaited.links.has(l.id))
    if (this.#way !== 'picture') return true
    const { block } = this.#spotOf(awaited)
    return !awaited.blocks.has(block) && textIn(doc, block) !== ''
  }
  #arrivedAt(awaited: Awaited): Spot {
    const { doc } = this.#view,
      spot = this.#spotOf(awaited),
      home = this.#home
    if (home.kind === 'cells') {
      this.#there = { kind: 'cells', id: home.into.table }
      return this.#view.writing.writer.state.head
    }
    if (home.kind === 'block') {
      this.#there = {
        kind: 'block',
        id: this.#way === 'picture' ? spot.block : (tableAround(doc, { from: spot, to: spot })?.table ?? spot.block),
        last: spot.block,
      }
      return spot
    }
    const { block } = awaited.after,
      from = this.#there?.kind === 'one' ? this.#there.over.from.at : this.#over.from.at,
      to = { block, at: Math.max(from, textIn(doc, block).length - awaited.rest) }
    this.#there = { kind: 'one', over: { from: { block, at: from }, to } }
    return to
  }
  get #content(): string {
    const { doc, writing } = this.#view,
      there = this.#there
    if (there === undefined) return ''
    if (there.kind === 'one') return textBetween(writing.text(), there.over.from, there.over.to)
    return this.#paragraphs(there.id)
      .map((p) => doc.inline(p).text)
      .join('\n')
  }
  get #wordsNow(): readonly (readonly (string | undefined)[])[] {
    const { doc } = this.#view,
      there = this.#there,
      home = this.#home,
      id = there === undefined || there.kind === 'one' ? undefined : readBlockId(there.id),
      table = id === undefined ? undefined : doc.find(id),
      corner = home.kind === 'cells' ? home.into : { fromRow: 0, fromColumn: 0 }
    return table === undefined ? [[this.#content]] : wordsIn(doc, table, this.#grid, corner)
  }
  #wordsOf(r: number, c: number): string {
    const cell = this.#grid[r]?.[c],
      linked = links(cell) ? this.#linkedWords[r]?.[c] : undefined
    return linked ?? (cell?.text ?? '').replaceAll('\n', '\v')
  }
  #paragraphs(block: string): readonly Element[] {
    const { doc } = this.#view,
      id = readBlockId(block),
      e = id === undefined ? undefined : doc.find(id)
    return e === undefined ? [] : doc.paragraphsOf(e)
  }
  #run(way: PasteWay, r: number, c: number, oldIsFine: boolean): RunInput {
    const cell = this.#grid[r]?.[c],
      address = way === 'linked' && links(cell) ? addressOfCopied(this.#from, r, c) : undefined
    return address === undefined
      ? { text: this.#wordsOf(r, c) }
      : { linked: { artifact: this.#from.file, address, ...(oldIsFine ? { oldIsFine } : {}) } }
  }
  #rows(way: PasteWay, oldIsFine: boolean): readonly (readonly CellInput[])[] {
    const columns = widest(this.#grid)
    return this.#grid.map((row, r) =>
      Array.from({ length: columns }, (_, c) => ({
        text: [this.#run(way, r, c, oldIsFine)],
        ...(isBold(row[c]) ? { style: { bold: true } } : {}),
      })),
    )
  }
  #made(
    way: PasteWay,
    { picture, allowed }: { readonly picture?: PictureOfCells; readonly allowed?: string },
  ): Made | undefined {
    const { doc, writing } = this.#view,
      flow = this.#view.flowOf(this.#over.from.block),
      there = this.#there,
      home = this.#home,
      old = allowed === 'oldIsFine',
      mayGo = there !== undefined || allowed === 'linksMayGo' ? { linksMayGo: true } : {}
    if (home.kind === 'cells') {
      const { table, fromRow, fromColumn, rows, columns } = home.into,
        content = this.#rows(way, old)
          .slice(0, rows - fromRow)
          .map((r) => r.slice(0, columns - fromColumn)),
        wide = Math.max(...content.map((r) => r.length))
      return {
        edits: [
          {
            ...setTableCells(
              table,
              areaAddress({
                fromRow,
                fromColumn,
                toRow: fromRow + content.length - 1,
                toColumn: fromColumn + wide - 1,
              }),
              { content },
            ),
            ...mayGo,
          },
        ],
        after: { block: writing.writer.state.head.block, by: 0, at: 0 },
      }
    }
    if (there?.kind === 'one') {
      const { from, to } = there.over
      return {
        edits: [{ ...setText(from.block, [this.#run(way, 0, 0, old)], { from: from.at, to: to.at }), ...mayGo }],
        after: { block: from.block, by: 0, at: atTheEnd },
      }
    }
    const block: BlockInput =
      home.kind === 'one'
        ? { paragraph: [this.#run(way, 0, 0, old)] }
        : picture !== undefined
          ? {
              picture: {
                upload: picture.upload,
                description: `Cells ${spanOfCopied(this.#from)}`,
                width: Math.min(
                  picture.width / pixelsInAPoint,
                  roomAt(doc, readBlockId(there?.kind === 'block' ? there.id : '') ?? null).width,
                ),
              },
            }
          : {
              table: {
                content: this.#rows(way, old).map((r) => [...r]),
                headingRows: hasHeading(this.#grid) ? 1 : 0,
                totalRow: false,
              },
            }
    if (there?.kind === 'block') {
      const here = this.#view.flowOf(there.last),
        at = here?.at.get(there.last) ?? 0,
        next = here?.ids[at + 1],
        first = this.#paragraphs(there.id)[0]?.attributes['k'] ?? there.last,
        before = here?.ids[(here.at.get(first) ?? 0) - 1],
        count = way === 'picture' ? 1 : this.#grid.length * widest(this.#grid)
      return {
        edits: [insertBlocks({ after: there.id }, [block]), { ...deleteBlocks([there.id]), ...mayGo }],
        after:
          next === undefined
            ? { block: before ?? there.last, by: count, at: atTheEnd }
            : { block: next, by: -1, at: atTheEnd },
      }
    }
    const made = flow === undefined ? undefined : pastedBlocks(doc, flow, this.#over, [block])
    return made === undefined
      ? undefined
      : {
          edits:
            allowed === 'linksMayGo'
              ? made.edits.map((e) => (/^(?:setText|deleteBlocks)$/.test(e.edit) ? { ...e, ...mayGo } : e))
              : made.edits,
          after: { ...made.after, at: atTheEnd },
        }
  }
  #put(way: PasteWay, how: { readonly picture?: PictureOfCells } = {}): boolean {
    const view = this.#view,
      { doc, host } = view,
      made = this.#made(way, how),
      before = this.#way,
      isFirst = before === undefined,
      { from, to } = this.#there?.kind === 'one' ? this.#there.over : this.#over,
      block = readBlockId(from.block)
    if (made === undefined || block === undefined) return false
    const back = (why: NotTaken): void => {
      draft.cancel()
      this.#awaited = undefined
      this.#way = before
      this.#refused(way, isFirst, why)
    }
    const draft = host.begin({ place: doc.placeOf(block), was: '', finish: () => undefined, refused: back })
    this.#way = way
    this.#awaited = {
      after: made.after,
      links: new Set(doc.margin.links.map((l) => l.id)),
      blocks: new Set(view.flowOf(from.block)?.ids),
      rest: textIn(doc, to.block).length - to.at,
    }
    this.#spot = view.writing.writer.state.head
    view.showPasted(this)
    view.changes()
    const refusal = draft.send(made.edits, isFirst ? says : `Paste as ${named[way]}`)?.refusal
    if (refusal !== undefined) {
      back({ reason: refusal.refused, message: refusal.message, by: undefined })
      return false
    }
    if (this.#home.kind === 'cells') {
      const { into } = this.#home
      if (into.fromRow + this.#grid.length > into.rows || into.fromColumn + widest(this.#grid) > into.columns)
        view.say('The table was too small for everything that was copied')
    }
    return true
  }
  #refused(way: PasteWay, isFirst: boolean, { message, by }: NotTaken): void {
    const view = this.#view,
      allowed = /"(\w+)": true/.exec(message)?.[1],
      words =
        by === undefined ? plainMessage(message) : `${by.name} is typing in this paragraph. Wait until they are done`,
      isMine = view.pasted === this
    if (way === 'linked' && isFirst && isMine && by === undefined && allowed !== 'linksMayGo') {
      if (this.#put('plain')) view.say(`Pasted without links. ${words}`)
      return
    }
    if (isFirst) view.showPasted(undefined)
    const made =
      isMine && by === undefined && (allowed === 'linksMayGo' || allowed === 'oldIsFine')
        ? this.#made(way, { allowed })
        : undefined
    if (made === undefined) view.send({ kind: 'ask', question: { kind: 'refused', says, message: words } })
    else
      view.send({
        kind: 'ask',
        question: { kind: 'confirm', says, ...permission(allowed), message: words, edits: made.edits },
      })
  }
}
export function cellsToPaste(
  view: DocView,
  from: CopiedCells | undefined,
  grid: CopiedGrid | undefined,
  over: Stretch,
): PastedCells | undefined {
  return from === undefined || grid === undefined || !fitsATable(grid)
    ? undefined
    : new PastedCells(view, from, grid, over)
}
