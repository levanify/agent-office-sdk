import type { NotTaken, RawEdit } from '@office/core'
import type { Frame } from '@office/draw'
import {
  addressOfCopied,
  plainMessage,
  spanOfCopied,
  type CopiedCells,
  type HtmlCell,
  type PasteWay,
  type PictureOfCells,
} from '@office/draw/editor'
import { pictureOfCells, beginWith } from '@office/draw/editor/effect'
import { findPlace } from '../model/address.ts'
import { textBodyOf } from '../model/shapes.ts'
import { bodyText } from '../model/text-body.ts'
import { tableRows } from '../read/shape-words.ts'
import { addressOfCells, tableSize, type CellBox } from './chosen-cells.ts'
import type { DeckView } from './deck-view.ts'
import { addPicture, addShape, addTable, deleteShapes, setTableCells } from './raw-edits.ts'
import { contentOf } from './shape-content.ts'
import { frameOnStage } from './stage.ts'
import type { Point } from './states/dragging.ts'

export type CopiedGrid = readonly (readonly (HtmlCell | undefined)[])[]
interface How {
  readonly picture?: PictureOfCells
  readonly allowed?: string
}
export interface Into {
  readonly table: string
  readonly box: CellBox
}
const mostLinked = 500,
  chip = { width: 46, height: 34, gap: 6 } as const
const links = (cell: HtmlCell | undefined): boolean => cell?.kept?.value !== undefined && cell.text !== ''

export function contentInto(
  view: DeckView,
  { table, box }: Into,
  rows: readonly (readonly unknown[])[],
  linksMayGo = false,
): { readonly edit: RawEdit; readonly fits: boolean } {
  const size = tableSize(view.elementOf(table)),
    content = rows.slice(0, size.rows - box.fromRow).map((r) => r.slice(0, size.columns - box.fromColumn)),
    wide = Math.max(1, ...content.map((r) => r.length))
  const at = addressOfCells({ ...box, toRow: box.fromRow + content.length - 1, toColumn: box.fromColumn + wide - 1 })
  return {
    edit: { ...setTableCells(view.addressOf(table), at, { content }), ...(linksMayGo ? { linksMayGo } : {}) },
    fits: content.length === rows.length && rows.every((r) => r.length <= size.columns - box.fromColumn),
  }
}

export class PastedCells {
  readonly #view: DeckView
  readonly #from: CopiedCells
  readonly #grid: CopiedGrid
  readonly #into: Into | undefined
  readonly #slide: string
  readonly ways: readonly PasteWay[]
  #way: PasteWay | undefined
  #shape: string | undefined
  #was = ''
  #shown: readonly (readonly string[])[] = []
  constructor(view: DeckView, from: CopiedCells, grid: CopiedGrid, into: Into | undefined) {
    this.#view = view
    this.#from = from
    this.#grid = grid
    this.#into = into
    this.#slide = view.choice.slide
    const linked = grid.flat().filter(links).length
    this.ways = [
      ...(linked > 0 && linked <= mostLinked ? (['linked'] as const) : []),
      'plain',
      ...(into === undefined ? (['picture'] as const) : []),
    ]
  }
  get way(): PasteWay | undefined {
    return this.#way
  }
  get isOneCell(): boolean {
    return this.#into === undefined && this.#grid.length === 1 && this.#grid[0]?.length === 1
  }
  get at(): Point | undefined {
    const { stage } = this.#view,
      shape = this.#into?.table ?? this.#shape,
      spot = shape === undefined ? undefined : this.#view.spot(shape)
    if (stage === undefined || spot === undefined) return undefined
    const { x, y, width, height } = frameOnStage(stage, spot.position)
    return {
      x: Math.max(chip.gap, Math.min(stage.width - chip.width - chip.gap, x + width + chip.gap)),
      y: Math.max(chip.gap, Math.min(stage.height - chip.height - chip.gap, y + height + chip.gap)),
    }
  }
  get #says(): string {
    return `Cells ${spanOfCopied(this.#from)}`
  }

  readonly begin = (): void => {
    const [first = 'plain'] = this.ways,
      many = first === 'plain' && this.#grid.flat().some(links)
    if (this.#put(first, {}) && many)
      this.#view.say(`Pasted without links, because a linked table has at most ${mostLinked} cells`)
  }
  readonly choose = (way: PasteWay): void => {
    const view = this.#view
    if (way === this.#way) return
    if (this.#shape !== undefined && contentOf(view.deck, this.#slide, [this.#shape]) !== this.#was) {
      view.showPasted(undefined)
      view.say('This has changed since you pasted it, so it stays as it is. Paste again')
      return
    }
    if (this.#way === 'linked') this.#shown = this.#wordsNow()
    if (way !== 'picture') {
      this.#put(way, {})
      return
    }
    const report = (): void => {
      view.say('We could not make a picture of those cells. Try again')
    }
    view.say('Making a picture of the cells')
    beginWith(
      pictureOfCells(view.host, this.#from),
      (picture) => {
        if (view.pasted !== this) view.say('No picture was put in, because you went on meanwhile')
        else if (picture === undefined) view.say('Those cells are too many for one picture')
        else this.#put('picture', { picture })
      },
      report,
    )
  }
  readonly arrived = (shape: string): boolean => {
    const { deck } = this.#view,
      at = `${this.#slide}/${shape}`
    const isMine =
      this.#way === 'linked'
        ? deck.margin.links.some((l) => l.artifact === this.#from.file && l.at.startsWith(`${at}/`))
        : this.#way !== 'picture' || contentOf(deck, this.#slide, [shape]).includes(JSON.stringify(this.#says))
    if (!isMine) return false
    this.#shape = shape
    this.#was = contentOf(deck, this.#slide, [shape])
    return true
  }

  #wordsNow(): readonly (readonly string[])[] {
    const { fromRow, fromColumn } = this.#into?.box ?? { fromRow: 0, fromColumn: 0 },
      shape = findPlace(this.#view.deck, `${this.#slide}/${this.#into?.table ?? this.#shape ?? ''}`)?.shape
    return shape === undefined
      ? []
      : this.isOneCell
        ? [[bodyText(textBodyOf(shape.shown))]]
        : tableRows(shape)
            .slice(fromRow)
            .map((row) => row.slice(fromColumn))
  }
  #rows(way: PasteWay, more: Readonly<Record<string, unknown>>): readonly (readonly unknown[])[] {
    const { file } = this.#from,
      columns = Math.max(...this.#grid.map((r) => r.length))
    return this.#grid.map((row, r) =>
      Array.from({ length: columns }, (_, c) => {
        const cell = row[c],
          address = way === 'linked' && links(cell) ? addressOfCopied(this.#from, r, c) : undefined
        return address === undefined
          ? (this.#shown[r]?.[c] ?? cell?.text ?? '')
          : { linked: { artifact: file, address, ...more } }
      }),
    )
  }
  #within({ width, height }: PictureOfCells): Frame {
    const { size } = this.#view.deck,
      {
        x,
        y,
        width: wide,
        height: high,
      } = (this.#shape === undefined ? undefined : this.#view.spot(this.#shape)?.position) ?? { x: 0, y: 0, ...size },
      scale = Math.min(wide / width, high / height)
    return {
      x: x + (wide - width * scale) / 2,
      y: y + (high - height * scale) / 2,
      width: width * scale,
      height: height * scale,
    }
  }
  #edits(way: PasteWay, { picture, allowed }: How): { readonly edits: readonly RawEdit[]; readonly fits: boolean } {
    const view = this.#view,
      { size } = view.deck,
      rows = this.#rows(way, allowed === 'oldIsFine' ? { oldIsFine: true } : {}),
      into = this.#into
    if (into !== undefined) {
      const { edit, fits } = contentInto(view, into, rows, allowed === 'linksMayGo' || this.#way !== undefined)
      return { edits: [edit], fits }
    }
    const instead = this.#shape === undefined ? [] : [deleteShapes([`${this.#slide}/${this.#shape}`])],
      one = rows[0]?.[0]
    if (picture !== undefined)
      return {
        edits: [...instead, addPicture(this.#slide, picture.upload, this.#says, this.#within(picture))],
        fits: true,
      }
    if (this.isOneCell) {
      const width = Math.min(size.width * 0.7, 480)
      return {
        edits: [
          ...instead,
          addShape(
            this.#slide,
            'text',
            { x: (size.width - width) / 2, y: size.height / 3, width, height: 36 },
            { text: typeof one === 'string' ? one : [one] },
          ),
        ],
        fits: true,
      }
    }
    return { edits: [...instead, newTable(view, this.#slide, rows)], fits: true }
  }
  #put(way: PasteWay, how: How): boolean {
    const view = this.#view,
      isFirst = this.#way === undefined,
      before = this.#way,
      { edits, fits } = this.#edits(way, how),
      at = this.#into === undefined ? `${this.#slide}/paste` : `${this.#slide}/${this.#into.table}`
    const draft = view.host.begin({
      place: at,
      was: '',
      finish: () => undefined,
      refused: (why) => {
        draft.cancel()
        this.#way = before
        this.#refused(way, isFirst, why)
      },
    })
    this.#way = way
    if (
      !view.putPasted(
        this,
        edits,
        isFirst
          ? 'Paste cells'
          : `Paste as ${way === 'linked' ? 'linked cells' : way === 'plain' ? 'plain text' : 'a picture'}`,
        { at, text: '', draft },
        this.#into === undefined,
      )
    ) {
      this.#way = before
      return false
    }
    if (!fits) view.say('The table was too small for everything that was copied')
    return true
  }
  #refused(way: PasteWay, isFirst: boolean, { message, by }: NotTaken): void {
    const view = this.#view,
      allowed = /"(\w+)": true/.exec(message)?.[1],
      words = by === undefined ? plainMessage(message) : `${by.name} is typing there. Wait until they are done`,
      says = 'Paste cells'
    if (view.pasted !== this) {
      view.send({ kind: 'ask', question: { kind: 'refused', says, message: words, at: [] } })
      return
    }
    if (way === 'linked' && isFirst && by === undefined && allowed !== 'linksMayGo') {
      if (this.#put('plain', {})) view.say(`Pasted without links. ${words}`)
      return
    }
    if (allowed === 'linksMayGo' || allowed === 'oldIsFine')
      view.send({
        kind: 'ask',
        question: {
          kind: 'confirm',
          says,
          title: allowed === 'oldIsFine' ? 'Link results that may be old?' : 'Paste over linked numbers?',
          yes: allowed === 'oldIsFine' ? 'Link them' : 'Paste over them',
          no: 'Cancel',
          message: words,
          edits: this.#edits(way, { allowed }).edits,
        },
      })
    else view.send({ kind: 'ask', question: { kind: 'refused', says, message: words, at: [] } })
  }
}
export function newTable(
  { deck: { size } }: DeckView,
  slide: string,
  rows: readonly (readonly unknown[])[],
  source?: { readonly artifact: string; readonly range: string; readonly sourceRevision: number },
): RawEdit {
  const columns = Math.max(...rows.map((r) => r.length)),
    width = Math.min(size.width * 0.86, columns * 110),
    height = source === undefined ? rows.length * 28 : Math.min(size.height * 0.86, rows.length * 28)
  return {
    ...addTable(
      slide,
      { x: (size.width - width) / 2, y: Math.max(20, (size.height - height) / 2), width, height },
      rows.length,
      columns,
    ),
    ...(source === undefined ? { content: rows } : { source }),
  }
}
