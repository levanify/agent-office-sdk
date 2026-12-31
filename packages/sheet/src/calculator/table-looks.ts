import { ownData } from '@office/core'
import type { Box } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { headingRowsOf } from '../model/pivot-fields.ts'
import { Colour, type Borders, type CellStyle, type Fill, type Line } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
const readColour = ownData(Colour)
export const insideOf = (box: Box | undefined, row: number, column: number): boolean =>
  box !== undefined && row >= box.fromRow && row <= box.toRow && column >= box.fromColumn && column <= box.toColumn

interface Part {
  readonly fill?: Fill
  readonly colour?: Colour
  readonly bold?: boolean
  readonly borders?: Borders
}
interface TableLook {
  readonly heading: Part
  readonly total: Part
  readonly first: Part
  readonly stripe: Part
  readonly body: Part
}
interface Placed {
  readonly name: string
  readonly headings: number
  readonly totals: boolean
  readonly firstColumn: boolean
  readonly lastColumn: boolean
  readonly rowStripes: boolean
  readonly columnStripes: boolean
  readonly box: Box
  readonly look: TableLook
}
const theme = (n: number, tint?: number): Colour => readColour(tint === undefined ? { theme: n } : { theme: n, tint })
const solid = (colour: Colour): Fill => ({ pattern: 'solid', colour })
const thin = (colour: Colour): Line => ({ kind: 'thin', colour }),
  medium = (colour: Colour): Line => ({ kind: 'medium', colour })

function lookNamed(name: string): { readonly look: TableLook; readonly exact: boolean } | undefined {
  const found = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name)
  if (found === null) return undefined
  const shade = found[1],
    n = Number(found[2]),
    group = Math.floor((n - 1) / 7),
    accent = (n - 1) % 7,
    own = accent === 0 ? theme(1) : theme(3 + accent),
    pale = accent === 0 ? theme(0, -0.14999847407452621) : theme(3 + accent, 0.79998168889431442),
    mid = accent === 0 ? theme(0, -0.249977111117893) : theme(3 + accent, 0.59999389629810485)
  const white = theme(0),
    black = theme(1),
    line = thin(own),
    soft = thin(accent === 0 ? theme(0, -0.249977111117893) : theme(3 + accent, 0.39997558519241921)),
    bold = { bold: true, colour: black }
  if (shade === 'Light' && group === 0)
    return {
      exact: true,
      look: {
        body: { colour: accent === 0 ? black : theme(3 + accent, -0.249977111117893) },
        stripe: { fill: solid(pale) },
        heading: { bold: true, borders: { top: line, bottom: line } },
        total: { bold: true, borders: { top: line, bottom: line } },
        first: { bold: true },
      },
    }
  if (shade === 'Light' && group === 1)
    return {
      exact: true,
      look: {
        body: { borders: { top: line, bottom: line, left: line, right: line } },
        stripe: {},
        heading: { bold: true, colour: white, fill: solid(own) },
        total: { bold: true, borders: { top: { kind: 'double', colour: own } } },
        first: { bold: true },
      },
    }
  if (shade === 'Light')
    return {
      exact: true,
      look: {
        body: { borders: { top: line, bottom: line, left: line, right: line } },
        stripe: { fill: solid(pale) },
        heading: { ...bold, borders: { bottom: medium(own) } },
        total: { ...bold, borders: { top: { kind: 'double', colour: own } } },
        first: bold,
      },
    }
  if (shade === 'Medium' && group === 0)
    return {
      exact: true,
      look: {
        body: { borders: { top: soft, bottom: soft } },
        stripe: { fill: solid(pale) },
        heading: { bold: true, colour: white, fill: solid(own) },
        total: { ...bold, borders: { top: { kind: 'double', colour: own } } },
        first: bold,
      },
    }
  if (shade === 'Medium' && group === 1) {
    const edge = thin(white),
      strong = { bold: true, colour: white, fill: solid(own) }
    return {
      exact: true,
      look: {
        body: { fill: solid(pale), borders: { top: edge, bottom: edge, left: edge, right: edge } },
        stripe: { fill: solid(mid) },
        heading: { ...strong, borders: { bottom: { kind: 'thick', colour: white } } },
        total: { ...strong, borders: { top: { kind: 'thick', colour: white } } },
        first: strong,
      },
    }
  }
  const strong = { bold: true, colour: white, fill: solid(own) }
  return {
    exact: false,
    look: {
      body: shade === 'Dark' ? { fill: solid(mid) } : { borders: { top: soft, bottom: soft } },
      stripe: { fill: solid(shade === 'Dark' ? pale : theme(0, -0.14999847407452621)) },
      heading: strong,
      total: strong,
      first: strong,
    },
  }
}

function pivotLook(): TableLook {
  const band: Part = { bold: true, colour: theme(1), fill: solid(theme(4, 0.79998168889431442)) },
    edge = thin(theme(4, 0.39997558519241921))
  return {
    body: {},
    stripe: {},
    first: {},
    heading: { ...band, borders: { bottom: edge } },
    total: { ...band, borders: { top: edge } },
  }
}

export class TableLooks {
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  #tables: readonly Placed[]
  readonly #made = new Map<CellStyle, Map<string, CellStyle>>()
  #doubts: readonly string[] = []
  constructor(book: WorkbookReader, sheet: SheetReader) {
    this.#book = book
    this.#sheet = sheet
    this.#tables = this.#prepare()
  }
  get notExact(): readonly string[] {
    return this.#doubts
  }
  readonly changed = (): void => {
    this.#tables = this.#prepare()
  }
  #prepare(): readonly Placed[] {
    const doubts: string[] = [],
      placed = this.#sheet.parts.tables.flatMap((table): readonly Placed[] => {
        const box = boxIn(this.#sheet, table.area),
          known = table.look === undefined || table.look === '' ? undefined : lookNamed(table.look)
        if (table.look !== undefined && table.look !== '' && known?.exact !== true)
          doubts.push(`The table style ${table.look} is drawn in a similar style`)
        return box === undefined || known === undefined
          ? []
          : [
              {
                name: table.look ?? '',
                headings: table.headings ? 1 : 0,
                totals: table.totals,
                firstColumn: table.firstColumn,
                lastColumn: table.lastColumn,
                rowStripes: table.rowStripes,
                columnStripes: table.columnStripes,
                box,
                look: known.look,
              },
            ]
      })
    this.#doubts = [...new Set(doubts)]
    const pivots = (this.#sheet.parts.pivots ?? []).flatMap((pivot): readonly Placed[] => {
      const box = boxIn(this.#sheet, pivot.area)
      return box === undefined
        ? []
        : [
            {
              name: 'pivot',
              headings: headingRowsOf(pivot),
              totals: true,
              firstColumn: false,
              lastColumn: false,
              rowStripes: false,
              columnStripes: false,
              box,
              look: pivotLook(),
            },
          ]
    })
    return [...placed, ...pivots]
  }
  readonly dress = (row: number, column: number, style: CellStyle): CellStyle => {
    const placed = this.#tables.find((t) => insideOf(t.box, row, column))
    if (placed === undefined) return style
    const { box, look } = placed,
      heading = row < box.fromRow + placed.headings,
      total = placed.totals && row === box.toRow,
      inside = row - box.fromRow - placed.headings,
      body = !heading && !total
    const edge = (placed.firstColumn && column === box.fromColumn) || (placed.lastColumn && column === box.toColumn),
      striped =
        body &&
        ((placed.rowStripes && inside % 2 === 0) || (placed.columnStripes && (column - box.fromColumn) % 2 === 0))
    const key = [
        placed.name,
        heading,
        total,
        striped,
        edge,
        row === box.fromRow,
        row === box.toRow,
        column === box.fromColumn,
        column === box.toColumn,
        inside === 0,
      ].join(),
      made = this.#made.get(style) ?? new Map<string, CellStyle>(),
      known = made.get(key)
    if (known !== undefined) return known
    const next = this.#dressed(style, {
      look,
      heading,
      total,
      striped,
      edge,
      last: {
        top: row === box.fromRow,
        bottom: row === box.toRow,
        left: column === box.fromColumn,
        right: column === box.toColumn,
      },
      inner: look.body.fill !== undefined,
    })
    made.set(key, next)
    this.#made.set(style, made)
    return next
  }
  #dressed(
    style: CellStyle,
    at: {
      readonly look: TableLook
      readonly heading: boolean
      readonly total: boolean
      readonly striped: boolean
      readonly edge: boolean
      readonly last: Readonly<Record<'top' | 'bottom' | 'left' | 'right', boolean>>
      readonly inner: boolean
    },
  ): CellStyle {
    const { look, heading, total, striped, edge, last, inner } = at,
      plain = this.#book.style(0),
      parts: readonly Part[] = [
        look.body,
        ...(striped ? [look.stripe] : []),
        ...(edge ? [look.first] : []),
        ...(heading ? [look.heading] : []),
        ...(total ? [look.total] : []),
      ]
    let fill: Fill | undefined,
      colour: Colour | undefined,
      bold = style.font.bold
    for (const part of parts) {
      fill = part.fill ?? fill
      colour = part.colour ?? colour
      bold ||= part.bold === true
    }
    const all = look.body.borders ?? {},
      from: Borders = {
        ...(last.top || inner ? { top: all.top } : {}),
        ...(last.bottom || inner ? { bottom: all.bottom } : {}),
        ...(last.left || inner ? { left: all.left } : {}),
        ...(last.right || inner ? { right: all.right } : {}),
        ...(heading ? look.heading.borders : {}),
        ...(total ? look.total.borders : {}),
      }
    const own = Object.fromEntries(
      Object.entries(style.borders).filter(
        ([, line]) => line !== undefined && (typeof line === 'boolean' || line.kind !== 'none'),
      ),
    )
    const usual = JSON.stringify(style.font.colour) === JSON.stringify(plain.font.colour)
    return {
      ...style,
      fill: style.fill.pattern === 'none' ? (fill ?? style.fill) : style.fill,
      borders: { ...from, ...own },
      font: { ...style.font, bold, ...(colour !== undefined && usual ? { colour } : {}) },
    }
  }
}
