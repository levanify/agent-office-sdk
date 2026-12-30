import {
  chartSays,
  openChart,
  ChartShelf,
  shelfContext,
  storedChart,
  withoutNote,
  type WritesCharts,
} from '@office/draw'
import { deck as deckType, emptyDeck, shapesOn, readDeck, writeDeck, type Deck } from '@office/deck'
import { chartsWritten, emptyWorkbook, readWorkbook, sheet as sheetType, writeWorkbook } from '@office/sheet'
import {
  chartsRead as chartsInText,
  chartsWritten as chartsPutInText,
  doc as docType,
  emptyDocument,
  readDocument,
  saveSnapshot,
  writeDocument,
  type DocReader,
} from '@office/doc'
import { OfficePackage, textOfBytes, writeXml } from '@office/ooxml'
import { isRefusal, type Context } from '@office/core'
import type { CellsOf } from './chart-chains.ts'
import type { Choices } from './choices.ts'
import { putBack } from './put-back.ts'

export interface Stirred {
  readonly said: string
  readonly back: () => void
}
export interface ChartHost {
  readonly file: WritesCharts<string>
  readonly on: string
  readonly embedded: boolean
  readonly context: Context
  readonly cells: CellsOf | undefined
  readonly latest: () => string
  readonly snapshot: () => string
  readonly saved: () => Uint8Array | undefined
  readonly lost: () => string | undefined
  readonly stir: (c: Choices) => Stirred | undefined
}
function shelf(kind: 'deck' | 'sheet'): ChartHost {
  const file = new ChartShelf(kind)
  let column = 1
  return {
    file,
    on: 'page',
    embedded: kind === 'deck',
    context: shelfContext(),
    latest: () => file.names.at(-1) ?? '',
    lost: () => undefined,
    saved: () => undefined,
    stir: () => undefined,
    cells:
      kind === 'deck'
        ? undefined
        : (rows) => {
            const first = column
            column += rows[0]?.length ?? 1
            rows.forEach((row, r) => {
              row.forEach((v, i) => {
                file.cells.set(`Data!${columnName(first + i)}${r + 1}`, v)
              })
            })
            return `Data!${columnName(first)}1:${columnName(column - 1)}${rows.length}`
          },
    snapshot: () =>
      file.names
        .map((name) => {
          const files = file.charts.files(name)
          return files === undefined ? '' : JSON.stringify(storedChart(files))
        })
        .join('\n'),
  }
}
const columnName = (n: number): string =>
  n <= 26 ? String.fromCharCode(64 + n) : columnName(Math.floor((n - 1) / 26)) + columnName(((n - 1) % 26) + 1)
const chartTexts = (deck: Deck): readonly string[] =>
  deck.slides.flatMap((s) =>
    shapesOn(deck.tree(s.path))
      .filter((shape) => shape.kind === 'chart')
      .map((shape) => {
        const files = deck.charts.files(`${s.id}/${shape.id}`)
        return files === undefined
          ? 'missing'
          : [
              writeXml(withoutNote(files.xml), false),
              files.workbook?.length ?? 0,
              files.overlay === undefined ? '' : writeXml(files.overlay, false),
            ].join('\n')
      }),
  )
function deck(): ChartHost {
  const file = emptyDeck('Charts'),
    context = shelfContext(),
    made = deckType.listed('addSlide')?.prepare(file, { layout: 'Title Only', where: 'end' }, context)
  if (made !== undefined && !isRefusal(made)) made.run(file)
  const slide = file.slides[0]
  if (slide === undefined) throw new Error('The slide was not added')
  return {
    file,
    on: 'Slide 1',
    embedded: true,
    context,
    cells: undefined,
    stir: () => undefined,
    saved: () => writeDeck(file).bytes,
    latest: () =>
      `${slide.id}/${
        shapesOn(file.tree(slide.path))
          .filter((s) => s.kind === 'chart')
          .at(-1)?.id ?? ''
      }`,
    lost: () => {
      const again = readDeck(writeDeck(file).bytes).deck,
        before = chartTexts(file),
        after = chartTexts(again)
      return before.length === after.length && before.every((text, i) => text === after[i])
        ? undefined
        : 'A chart is not the same after saving and opening'
    },
    snapshot: () => {
      const saved = OfficePackage.open(writeDeck(file).bytes)
      return saved.paths.map((path) => `${path}\n${textOfBytes(saved.bytes(path) ?? new Uint8Array())}`).join('\n')
    },
  }
}
function workbook(): ChartHost {
  const file = emptyWorkbook('Charts'),
    context = shelfContext(),
    [first] = file.sheets
  if (first === undefined) throw new Error('A workbook has a sheet')
  const view = chartsWritten(file)
  let column = 1
  const change = (name: string, input: unknown): Stirred | undefined => {
    const ready = sheetType.listed(name)?.prepare(file, input, context),
      done = ready === undefined || isRefusal(ready) ? undefined : ready.run(file)
    return done === undefined || isRefusal(done)
      ? undefined
      : {
          said: `${name} ${JSON.stringify(input)}`,
          back: () => {
            const step = sheetType.inverses.find((i) => i.name === done.edit)
            if (step !== undefined) putBack(step, file, done.recorded)
          },
        }
  }
  const named = (): string => (first.name.includes(' ') ? `'${first.name.replaceAll("'", "''")}'` : first.name),
    saved = (): Uint8Array => writeWorkbook(file, { copy: 'full', now: context.now }).bytes
  const ids = (): readonly string[] => first.parts.drawings.map((d) => d.id)
  return {
    stir: (c) => {
      const on = named(),
        across = columnName(c.whole(1, Math.max(1, column - 1))),
        down = c.whole(1, 8)
      switch (c.whole(0, 10)) {
        case 0:
          return change('insertRows', { before: `${on}!${down}`, count: c.whole(1, 2) })
        case 1:
          return change('deleteRows', { rows: [`${on}!${down}:${down}`] })
        case 2:
          return change('insertColumns', { before: `${on}!${across}`, count: 1 })
        case 3:
          return change('deleteColumns', { columns: [`${on}!${across}:${across}`] })
        case 4:
          return change('renameSheet', { sheet: first.name, name: c.one(['Data', "Bob's & data", 'Plan 2026']) })
        case 5:
          return change('moveCells', { from: `${on}!${across}1:${across}8`, to: `${on}!${across}40` })
        case 6:
          return change('setHidden', { rows: [`${on}!${down}:${down}`], hidden: true })
        case 7:
          return change('setHidden', { rows: [`${on}!1:8`], hidden: false })
        case 8:
          return change('setCells', { at: `${on}!${across}${down}`, values: [[2025], [2026]] })
        case 9:
          return change('setStyle', {
            range: `${on}!${across}${down}:${across}${down + c.whole(0, 3)}`,
            numberFormat: c.one(['0"A"', '0"E"', '0.0"x"', 'General']),
          })
        default:
          return change('setCells', { at: `${on}!${across}${down}`, values: [[c.one([12.5, -4, 'text', 0])]] })
      }
    },
    file: view,
    get on() {
      return `${named()}!H2`
    },
    saved,
    embedded: false,
    context,
    latest: () => ids().at(-1) ?? '',
    cells: (rows) => {
      const from = column === 1 ? 1 : Math.max(first.used.columns, column) + 6,
        name = named(),
        set = sheetType
          .listed('setCells')
          ?.prepare(
            file,
            { at: `${name}!${columnName(from)}1`, values: rows.map((r) => r.map((v) => v ?? '')) },
            context,
          )
      if (set === undefined || isRefusal(set) || isRefusal(set.run(file))) throw new Error('The cells were not filled')
      column = from + (rows[0]?.length ?? 1)
      return `${name}!${columnName(from)}1:${columnName(column - 1)}${rows.length}`
    },
    lost: () => {
      const again = readWorkbook(saved(), { title: 'Charts', zone: 'UTC' }).book,
        reread = chartsWritten(again).charts,
        before = ids().map((id) => said(view.charts.files(id))),
        after = again.sheets.flatMap((s) => s.parts.drawings.map((d) => said(reread.files(d.id))))
      const at = before.findIndex((text, i) => text !== after[i])
      return at < 0 && before.length === after.length
        ? undefined
        : `A chart is not the same after saving and opening: ${before[at] ?? ''}\n  became\n${after[at] ?? ''}`
    },
    snapshot: () =>
      ids()
        .map((id) => {
          const files = view.charts.files(id)
          return files === undefined
            ? 'missing'
            : `${JSON.stringify(view.charts.seatOf(id))}${JSON.stringify(storedChart(files))}`
        })
        .join('\n'),
  }
}
const said = (files: ReturnType<WritesCharts['charts']['files']>): string => {
  const opened = files === undefined ? undefined : openChart(files)
  return opened === undefined
    ? 'missing'
    : opened.kind === 'kept'
      ? opened.why
      : JSON.stringify(chartSays(opened.chart))
}
const textCharts = (doc: DocReader): readonly string[] => {
  const { charts } = chartsInText(doc),
    out: string[] = []
  for (let n = 1; ; n++) {
    const at = charts.find(`chart ${n}`)
    if (isRefusal(at)) return out
    out.push(JSON.stringify([said(charts.files(at)), charts.files(at)?.workbook?.length]))
  }
}
function document(): ChartHost {
  const file = emptyDocument('Charts'),
    context = shelfContext(),
    view = chartsPutInText(file),
    saved = (): Uint8Array => writeDocument(file).bytes
  const change = (name: string, input: unknown): Stirred | undefined => {
    const ready = docType.listed(name)?.prepare(file, input, context),
      done = ready === undefined || isRefusal(ready) ? undefined : ready.run(file)
    return done === undefined || isRefusal(done)
      ? undefined
      : {
          said: `${name} ${JSON.stringify(input)}`,
          back: () => {
            const step = docType.inverses.find((i) => i.name === done.edit)
            if (step !== undefined) putBack(step, file, done.recorded)
          },
        }
  }
  return {
    file: {
      ...view,
      charts: { ...view.charts, seat: (wanted, asked) => view.charts.seat({ ...wanted, on: 'end' }, asked) },
    },
    on: 'end',
    embedded: true,
    context,
    cells: undefined,
    saved,
    latest: () => {
      let last = ''
      for (let n = 1; ; n++) {
        const at = view.charts.find(`chart ${n}`)
        if (isRefusal(at)) return last
        last = at
      }
    },
    snapshot: () => textOfBytes(saveSnapshot(file)),
    lost: () => {
      const before = textCharts(file),
        after = textCharts(readDocument(saved(), 'Charts').doc)
      return JSON.stringify(before) === JSON.stringify(after)
        ? undefined
        : 'A chart is not the same after saving and opening'
    },
    stir: (c) => {
      const paragraph = `paragraph ${c.whole(1, Math.max(1, file.paragraphs.length))}`
      switch (c.whole(0, 3)) {
        case 0:
          return change('insertBlocks', {
            where: { before: paragraph },
            blocks: [{ paragraph: 'Words & more', named: 'Heading 1' }],
          })
        case 1:
          return change('addTable', {
            where: { after: paragraph },
            content: [
              ['A', 'B'],
              ['1', '2'],
            ],
          })
        case 2:
          return change('setHeaderFooter', { kind: 'footer', content: [{ paragraph: 'Confidential' }] })
        default:
          return change('setSection', { direction: c.one(['landscape', 'portrait']) })
      }
    },
  }
}
export const hosts = {
  workbook,
  document,
  shelf: (): ChartHost => shelf('deck'),
  cells: (): ChartHost => shelf('sheet'),
  deck,
} as const
