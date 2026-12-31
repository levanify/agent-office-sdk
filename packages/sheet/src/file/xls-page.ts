import { ownData } from '@office/core'
import type { Area } from '../model/cell.ts'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import { Filter, Page, View } from '../model/sheet-parts.ts'
import type { Colour } from '../model/style.ts'
import type { Sheet } from '../model/workbook.ts'
import { areaOf } from './places.ts'
import { badXls } from './xls-container.ts'
import { areasOf, type BuiltIns } from './xls-links.ts'
import type { Biff } from './xls-records.ts'
const readFilter = ownData(Filter)
const readPage = ownData(Page)
const readView = ownData(View)

interface Merge {
  readonly fromRow: number
  readonly toRow: number
  readonly fromColumn: number
  readonly toColumn: number
}
const mostMerges = 65536,
  margins = ['left', 'right', 'top', 'bottom'] as const,
  switches: ReadonlyMap<number, 'headings' | 'gridLines' | 'centredAcross' | 'centredDown'> = new Map([
    [0x2a, 'headings'],
    [0x2b, 'gridLines'],
    [0x83, 'centredAcross'],
    [0x84, 'centredDown'],
  ])
const between = (value: number, least: number, most: number): number | undefined =>
  value >= least && value <= most ? value : undefined
export function boxIn8(body: Biff, at: number): Merge {
  return {
    fromRow: body.word(at) + 1,
    toRow: body.word(at + 2) + 1,
    fromColumn: Math.min(body.word(at + 4), 255) + 1,
    toColumn: Math.min(body.word(at + 6), 255) + 1,
  }
}
export function boxesIn8(body: Biff, at: number): readonly Merge[] {
  const count = Math.min(body.word(at), Math.floor((body.bytes.length - at - 2) / 8))
  return Array.from({ length: count }, (_, i) => boxIn8(body, at + 2 + 8 * i)).filter(
    (box) => box.fromRow <= box.toRow && box.fromColumn <= box.toColumn,
  )
}
export class LegacyPage {
  readonly #sheet: Sheet
  readonly #colour: (index: number) => Colour | undefined
  readonly #page: Record<string, unknown>
  readonly #margins: Record<string, unknown>
  readonly #merges: Merge[] = []
  #view: Record<string, unknown> = {}
  #frozen = false
  #split = { frozenRows: 0, frozenColumns: 0 }
  #fits = false
  #filtered: 'no' | 'plain' | 'with conditions' = 'no'
  constructor(sheet: Sheet, colour: (index: number) => Colour | undefined) {
    this.#sheet = sheet
    this.#colour = colour
    this.#page = {}
    this.#margins = {
      ...sheet.parts.page.margins,
      top: 1,
      bottom: 1,
      left: 0.75,
      right: 0.75,
      header: 0.5,
      footer: 0.5,
    }
  }
  take(type: number, body: Biff): void {
    const side = margins[type - 0x26],
      flag = switches.get(type)
    if (type === 0xe5) {
      for (const m of boxesIn8(body, 0)) if (m.fromRow < m.toRow || m.fromColumn < m.toColumn) this.#merges.push(m)
      if (this.#merges.length > mostMerges) badXls('Too many merged cells.')
    } else if (type === 0x23e) this.#window(body)
    else if (type === 0x41) this.#split = { frozenColumns: body.word(0), frozenRows: body.word(2) }
    else if (type === 0xa0) {
      const zoom = body.word(2) === 0 ? undefined : between(Math.round((100 * body.word(0)) / body.word(2)), 10, 400)
      if (zoom !== undefined) this.#view['zoom'] = zoom
    } else if (type === 0x862 && body.bytes.length >= 20) {
      const index = body.long(16) & 127,
        colour = index < 64 ? this.#colour(index) : undefined
      if (colour !== undefined) this.#view['tabColour'] = colour
    } else if (type === 0x81) this.#fits = (body.word(0) & 0x100) > 0
    else if (side !== undefined) this.#margins[side] = between(body.number(0), 0, 49) ?? 0.75
    else if (flag !== undefined) this.#page[flag] = body.word(0) !== 0
    else if (type === 0x14 || type === 0x15) {
      const said = body.bytes.length < 3 ? '' : body.text(3, body.word(0), (body.byte(2) & 1) !== 0)
      if (said !== '' && said.isWellFormed()) this.#page[type === 0x14 ? 'header' : 'footer'] = said
    } else if (type === 0xa1) this.#setup(body)
    else if (type === 0x1b || type === 0x1a) {
      const at = Array.from({ length: Math.min(body.word(0), Math.floor((body.bytes.length - 2) / 6)) }, (_, i) =>
        body.word(2 + 6 * i),
      ).filter((n) => n > 0 && n < (type === 0x1b ? 65535 : 255))
      if (type === 0x1b) this.#page['rowBreaks'] = at.map(rowKey)
      else this.#page['columnBreaks'] = at.map(columnKey)
    } else if (type === 0x9d && body.word(0) > 0 && this.#filtered === 'no') this.#filtered = 'plain'
    else if (type === 0x9e) this.#filtered = 'with conditions'
  }
  finish(names: BuiltIns | undefined, note: (text: string) => void): void {
    const sheet = this.#sheet,
      { view, page } = sheet.parts,
      repeated = names?.repeated === undefined ? [] : areasOf(names.repeated),
      printed = names?.printed === undefined ? [] : areasOf(names.printed),
      filtered = names?.filtered === undefined ? undefined : areasOf(names.filtered)[0]
    const rows = repeated.find((r) => r.shape === 'rows')?.area,
      columns = repeated.find((r) => r.shape === 'columns')?.area
    sheet.putPart('merges', this.#apart())
    sheet.putPart('view', readView({ ...view, ...this.#view, ...(this.#frozen ? this.#split : {}) }))
    sheet.putPart(
      'page',
      readPage({
        ...page,
        ...this.#page,
        margins: this.#margins,
        printAreas: printed.map((p) => p.area),
        ...(rows === undefined ? {} : { repeatRows: rows }),
        ...(columns === undefined ? {} : { repeatColumns: columns }),
      }),
    )
    if (this.#filtered === 'no' || filtered === undefined) return
    sheet.putPart('filter', readFilter({ area: filtered.area, columns: [] }))
    if (this.#filtered === 'with conditions')
      note('The conditions of filters were left out. The rows that they hid stay hidden.')
  }
  #window(body: Biff): void {
    const flags = body.word(0)
    this.#frozen = (flags & 8) !== 0
    this.#view = {
      ...this.#view,
      formulas: (flags & 1) !== 0,
      gridLines: (flags & 2) !== 0,
      headings: (flags & 4) !== 0,
      zeros: (flags & 16) !== 0,
      fromRight: (flags & 64) !== 0,
    }
  }
  #setup(body: Biff): void {
    const flags = body.word(10),
      page = this.#page
    this.#margins['header'] = between(body.number(16), 0, 49) ?? 0.5
    this.#margins['footer'] = between(body.number(24), 0, 49) ?? 0.5
    page['overThenDown'] = (flags & 1) !== 0
    if (this.#fits) {
      page['fitWide'] = body.word(6)
      page['fitTall'] = body.word(8)
    }
    if ((flags & 4) !== 0) return
    page['landscape'] = (flags & 0x42) === 0
    page['paper'] = between(body.word(0), 1, 118) ?? page['paper'] ?? 1
    const scale = between(body.word(2), 10, 400)
    if (!this.#fits && scale !== undefined && scale !== 100) page['scale'] = scale
  }
  #apart(): readonly Area[] {
    const kept: Merge[] = []
    let open: readonly Merge[] = []
    for (const one of this.#merges.toSorted((a, b) =>
      a.fromRow === b.fromRow ? a.fromColumn - b.fromColumn : a.fromRow - b.fromRow,
    )) {
      if (one.toRow > mostRows || one.toColumn > mostColumns) continue
      open = open.filter((m) => m.toRow >= one.fromRow)
      if (open.some((m) => m.fromColumn <= one.toColumn && one.fromColumn <= m.toColumn)) continue
      open = [...open, one]
      kept.push(one)
    }
    return kept.map(areaOf)
  }
}
