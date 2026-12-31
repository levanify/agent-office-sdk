import { taking, Amount, defineEdit, isRefusal, listOf, record, refuse } from '@office/core'
import { Schema, Struct } from 'effect'
import { storeFormula } from '../../calculator/formula-text.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { saysNo } from '../../changing/refusing.ts'
import { formulaFrom, locate } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import { quotedSheet, writeBox } from '../../model/address.ts'
import { areaIn, boxIn, crosses } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { plainColour } from '../../model/plain-colour.ts'
import { placeOfArea } from '../../model/place.ts'
import { Sparkline } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
const readSparkline = Schema.decodeUnknownSync(Sparkline)

const hex = Schema.String.check(Schema.isPattern(/^#[a-fA-F0-9]{6}$/)),
  limit = Schema.optional(Schema.Finite),
  inked = (colour: string) => ({ rgb: colour.toUpperCase() })
export const setSparkline = defineEdit<WorkbookReader, Workbook>()({
  name: 'setSparkline',
  version: 1,
  role: 'editor',
  says: 'Bind inline trends to rows or columns. Null source removes them',
  input: taking({
    target: RangeAddress,
    source: Schema.NullOr(RangeAddress),
    kind: Schema.optional(Schema.Literals(['line', 'column', 'winLoss'])),
    empty: Schema.optional(Schema.Literals(['zero', 'gap', 'span'])),
    shared: Schema.optional(Schema.Boolean),
    markers: Schema.optional(Schema.Boolean),
    axis: Schema.optional(Schema.Boolean),
    colour: Schema.optional(hex),
    least: limit.annotate({ description: 'Start of the scale' }),
    most: limit,
    width: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.25), Schema.isLessThanOrEqualTo(6)),
    ).annotate({
      description: 'Of the line, in points',
    }),
    backwards: Schema.optional(Schema.Boolean).annotate({ description: 'From right to left' }),
    marks: Schema.optional(
      taking(
        Struct.map(taking({ first: hex, last: hex, highest: hex, lowest: hex, negative: hex }).fields, Schema.optional),
      ),
    ).annotate({ description: 'Colours for single points' }),
  }),
  stored: record({
    sheet: SheetId,
    area: Area,
    lines: listOf(Sparkline),
    data: Schema.optional(record({ sheet: SheetId, area: Area })),
  }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (
    book,
    {
      target,
      source,
      kind = 'line',
      empty = 'gap',
      shared,
      colour,
      markers = false,
      axis = false,
      least,
      most,
      width: lineWidth,
      backwards,
      marks,
    },
    { ids },
  ) => {
    const to = locate(book, target)
    if (isRefusal(to)) return to
    const { box, area } = to,
      sheet = to.sheet.id
    if (source === null) return { sheet, area, lines: [] }
    const from = locate(book, source)
    if (isRefusal(from)) return from
    if (from.sheet.id === sheet && crosses(from.box, box))
      return refuse('invalid', 'Keep the data and its inline trends separate')
    const rows = box.toRow - box.fromRow + 1,
      columns = box.toColumn - box.fromColumn + 1
    const height = from.box.toRow - from.box.fromRow + 1,
      width = from.box.toColumn - from.box.fromColumn + 1
    const across = columns === 1 && rows === height,
      down = rows === 1 && columns === width
    if (!across && !down) return refuse('invalid', 'Give one target cell per source row or one per source column')
    if (rows * columns > 500 || (across ? width : height) > 5_000 || height * width > 100_000)
      return refuse('invalid', 'Use at most 500 trends, 5,000 values per trend and 100,000 cells in total')
    if (kind !== 'line' && (markers || empty === 'span'))
      return refuse('invalid', 'Only line trends have markers or join points across gaps')
    if (shared === true && (least !== undefined || most !== undefined))
      return refuse('invalid', 'Give either a shared scale or your own limits')
    if (kind === 'winLoss' && (least !== undefined || most !== undefined))
      return refuse('invalid', 'Win and loss bars have no scale')
    if (least !== undefined && most !== undefined && least >= most)
      return refuse('invalid', 'The lowest value of the scale must be below the highest')
    if (kind !== 'line' && lineWidth !== undefined) return refuse('invalid', 'Only line trends have a width')
    const { negative, ...points } = marks ?? {},
      extra = {
        ...(least === undefined ? {} : { least: Schema.decodeUnknownSync(Amount)(least) }),
        ...(most === undefined ? {} : { most: Schema.decodeUnknownSync(Amount)(most) }),
        ...(lineWidth === undefined ? {} : { width: Schema.decodeUnknownSync(Amount)(lineWidth) }),
        ...(backwards === true ? { backwards } : {}),
        ...(negative === undefined ? {} : { negative: inked(negative) }),
        ...(Object.keys(points).length === 0
          ? {}
          : {
              points: Object.fromEntries(
                Object.entries(points).flatMap(([name, value]) => (value === undefined ? [] : [[name, inked(value)]])),
              ),
            }),
      }
    const style = kind === 'winLoss' ? 'stacked' : kind
    const members =
      shared === true
        ? to.sheet.parts.sparklines.filter((line) => {
            const at = boxIn(to.sheet, line.at)
            return at !== undefined && crosses(box, at)
          })
        : []
    const [first] = members
    const same =
      Object.keys(extra).length === 0 &&
      first?.group !== undefined &&
      members.length === rows * columns &&
      new Set(members.map((line) => line.at.fromRow + '/' + line.at.fromColumn)).size === members.length &&
      members.every(
        (line) =>
          line.group === first.group &&
          line.kind === style &&
          line.markers === markers &&
          line.axis === axis &&
          (line.empty ?? 'gap') === empty &&
          (colour === undefined ||
            (plainColour(line.colour, book.theme) ?? '#376092').toUpperCase() === colour.toUpperCase()),
      )
    const look = same
      ? first
      : {
          kind: style,
          markers,
          axis,
          ...(empty === 'gap' ? {} : { empty }),
          ...(shared === true ? { group: 'group-' + seedFrom(ids) } : {}),
          ...(colour === undefined ? {} : { colour: inked(colour) }),
          ...extra,
        }
    const lines: Sparkline[] = []
    for (let i = 0; i < rows * columns; i++) {
      const r = box.fromRow + (across ? i : 0),
        c = box.fromColumn + (across ? 0 : i)
      const at = areaIn(to.sheet, { fromRow: r, toRow: r, fromColumn: c, toColumn: c })
      if (at === undefined) return refuse('deleted', 'The destination is gone')
      const part = across
        ? { ...from.box, fromRow: from.box.fromRow + i, toRow: from.box.fromRow + i }
        : { ...from.box, fromColumn: from.box.fromColumn + i, toColumn: from.box.fromColumn + i }
      const formula = formulaFrom(book, '=' + quotedSheet(from.sheet.name) + '!' + writeBox(part), {
        sheet,
        row: at.fromRow,
        column: at.fromColumn,
      })
      if (isRefusal(formula)) return formula
      lines.push(readSparkline({ ...look, at, source: storeFormula(formula) }))
    }
    return { sheet, area, lines, data: { sheet: from.sheet.id, area: from.area } }
  },
  check: (book, { sheet, area }) =>
    within(hereOf(book, sheet, area), 'The sparkline cells', (here) =>
      saysNo(whyProtected(here.sheet, 'formatCells', 'changing inline trends')),
    ),
  touches: (_book, { sheet, area, data }) => [
    { writes: placeOfArea(sheet, area), what: 'format' },
    ...(data === undefined ? [] : [{ uses: placeOfArea(data.sheet, data.area), what: 'existence' as const }]),
  ],
  apply: (book, { sheet, area, lines }) =>
    undoable(book, (to) => {
      const on = to.sheet(sheet),
        box = boxIn(on, area)
      const keep = on.parts.sparklines.filter((line) => {
        const at = boxIn(on, line.at)
        return box === undefined || at === undefined || !crosses(box, at)
      })
      to.part(sheet, 'sparklines', [...keep, ...lines])
    }),
  example: { target: 'Revenue!H8', source: 'Revenue!B8:E8', kind: 'line' },
})
