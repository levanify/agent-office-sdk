import { OpenArtifact, type Context, type RawEdit } from '@office/core'
import { sheet, sheetWith, type RustModule, type Workbook, type WorkbookReader } from '@office/sheet'
import { anyFormula, anyValue } from './any-formula.ts'

type Random = (most: number) => number
type Cell = NonNullable<ReturnType<WorkbookReader['sheets'][number]['cell']>>
type OpenBook = OpenArtifact<WorkbookReader, Workbook>
type Undo = Parameters<OpenBook['accept']>[0]
const edits = 60,
  nearly = 1e-12,
  letters = 'ABCDEFGHIJKL',
  letter = (n: number): string => letters[n] ?? 'A',
  now = { now: '2026-12-19T09:00:00', fresh: 'no' } as const

function randomFrom(seed: number): Random {
  let state = seed
  return (most) => {
    state = (state * 48_271) % 2_147_483_647
    return state % most
  }
}
function contextOf(first: string): Context {
  let made = 0
  return {
    ids: { next: () => `${first}${++made}` },
    author: 'u_1',
    now: '2026-12-19T09:00:00.000Z',
    linked: () => undefined,
    upload: () => undefined,
  }
}
const uncertain = 'uncertain'
function valueOf(cell: Cell | undefined): unknown {
  if (cell?.result === undefined) return cell?.typed ?? null
  return 'value' in cell.result ? cell.result.value : uncertain
}
const isOpenList = (cell: Cell | undefined): boolean => cell?.spilledFrom !== undefined && valueOf(cell) === uncertain
function isSame(a: unknown, b: unknown): boolean {
  if (typeof a === 'number' && typeof b === 'number')
    return Math.abs(a - b) <= nearly * Math.max(1, Math.abs(a), Math.abs(b))
  return JSON.stringify(a) === JSON.stringify(b)
}
const openLists = (book: WorkbookReader): string =>
  JSON.stringify(
    book.sheets
      .flatMap((on) =>
        [...on.filledRows].flatMap(([row, line]) =>
          [...line].flatMap(([column, cell]) => (isOpenList(cell) ? [`${on.id} ${row} ${column}`] : [])),
        ),
      )
      .sort((a, b) => (a < b ? -1 : 1)),
  )
const isEndless = (one: WorkbookReader, another: WorkbookReader): boolean =>
  one.sheets.some((on) =>
    [...on.filledRows].some(([row, line]) =>
      [...line].some(
        ([column, cell]) =>
          cell.formula?.kind === 'dynamic' &&
          valueOf(cell) === uncertain &&
          isSame(valueOf(another.sheet(on.id)?.cell(row, column)), { error: '#SPILL!' }),
      ),
    ),
  )
function firstApart(one: WorkbookReader, another: WorkbookReader): string | undefined {
  for (const on of one.sheets)
    for (const [row, line] of on.filledRows)
      for (const [column, cell] of line) {
        const other = another.sheet(on.id)?.cell(row, column),
          a = valueOf(cell),
          b = valueOf(other)
        if (isSame(a, b) || isOpenList(cell) || isOpenList(other)) continue
        const place = `Row ${on.rows.positionOf(row) ?? 0}, column ${on.columns.positionOf(column) ?? 0} of ${on.name}`
        return `${place} is ${JSON.stringify(a)}, and ${JSON.stringify(b)} in the other engine`
      }
  return undefined
}
const onlyUnsureApart = (one: WorkbookReader, another: WorkbookReader): boolean =>
  one.sheets.every((on) =>
    [...on.filledRows].every(([row, line]) =>
      [...line].every(([column, cell]) => {
        const a = valueOf(cell),
          b = valueOf(another.sheet(on.id)?.cell(row, column))
        return a === uncertain || b === uncertain || isSame(a, b)
      }),
    ),
  )
function staysUnsure(usual: OpenBook, rust: OpenBook, engine: RustModule): boolean {
  if (!onlyUnsureApart(usual.reader, rust.reader) || !onlyUnsureApart(rust.reader, usual.reader)) return false
  const again: OpenBook = new OpenArtifact(sheetWith(engine), rust.save())
  again.request([{ edit: 'recalculate' }], contextOf('again'), now)
  return firstApart(usual.reader, again.reader) === undefined && firstApart(again.reader, usual.reader) === undefined
}
function repeatsItself(book: OpenBook): boolean {
  return [{ edit: 'recalculate' }, { edit: 'insertRows', before: 'First!900:900', count: 1 }].every((edit) => {
    const again: OpenBook = new OpenArtifact(sheet, book.save())
    again.request([edit], contextOf('again'), now)
    return firstApart(book.reader, again.reader) === undefined && firstApart(again.reader, book.reader) === undefined
  })
}
function formula(random: Random): string {
  const cell = (): string => `${letter(random(6))}${1 + random(16)}`,
    range = (): string => `${cell()}:${cell()}`,
    row = 1 + random(12),
    beyond = (): string => `${letter(random(4))}${row}:${letter(6 + random(5))}${row + random(12)}`,
    criterion = (): string => ['<>0', '<>', '', '>1', '<5', '=0', '3', '<>x', 'x*'][random(9)] ?? '',
    all = [
      `${cell()}*2+${cell()}`,
      `SUM(${range()})`,
      `IF(${cell()}>3,${cell()},${cell()}-1)`,
      `SUMIFS(A1:A12,B${1 + random(6)}:B${12 + random(6)},">"&${cell()})`,
      `SUMPRODUCT((A1:A9>${random(5)})*B1:B9)`,
      `XLOOKUP(${cell()},A1:A16,B1:B16,-1,${random(3) - 1})`,
      `INDEX(A1:D9,${1 + random(9)},${1 + random(4)})`,
      `SEQUENCE(${1 + random(4)},${1 + random(2)},${cell()})`,
      `SUM(${cell()}#)`,
      `SUM(FILTER(A1:A9,B1:B9>${random(4)},0))`,
      `FILTER(A1:A${3 + random(9)},B1:B${3 + random(9)}>${random(4)},0)`,
      `SORT(${cell()}#)`,
      `LET(x,${cell()},x*x+Rate)`,
      `NPV(0.1,${range()})`,
      `IRR(${range()})`,
      `TEXT(${cell()}*1234.5,"${['#,##0.00;(#,##0)', '0.0%', 'd mmm yyyy h:mm', '0.0E+00', '[>9]0"x";General'][random(5)]?.replaceAll('"', '""') ?? ''}")`,
      `SEARCH("a",PROPER(TEXT(${cell()},"mmmm")))`,
      `MAXIFS(A1:A9,B1:B9,">${random(5)}")-MINIFS(A1:A9,C1:C9,"<${random(9)}")`,
      `AVERAGEIF(${range()},"<>${random(5)}")`,
      `PMT(${cell()}/100,${1 + random(20)},${cell()})`,
      `IPMT(0.05,${1 + random(5)},5,${cell()},${cell()})`,
      `XIRR(A1:A${3 + random(5)},B1:B${3 + random(5)})`,
      `${['MEDIAN', 'STDEV.S', 'VAR.P', 'AVERAGEA', 'GEOMEAN'][random(5)] ?? ''}(${range()},${cell()})`,
      `PERCENTILE.INC(${range()},0.${random(10)})`,
      `RANK.EQ(${cell()},${range()},${random(2)})`,
      `SLOPE(A1:A9,B1:B9)+CORREL(A1:A${8 + random(2)},C1:C9)`,
      `LARGE(${range()},${1 + random(4)})-ROUND(SIN(${cell()}),4)`,
      `CEILING(${cell()},0.5)+MROUND(${cell()},3)`,
      `DDB(${cell()},1,5,${1 + random(5)})-SLN(${cell()},2,4)`,
      `SUM(OFFSET(A1,0,0,${1 + random(5)},2))`,
      `TEXT(${cell()},"0.0")&"x"`,
      `IFERROR(${cell()}/${cell()},-1)`,
      `MAP(A1:A3,LAMBDA(v,v+${cell()}))`,
      `SUM(First:Second!A1:A${1 + random(9)})`,
      `SUM(TAKE(${range()},,${random(5) - 2}))+SUM(N(DROP(A1:A9,${random(4)})))`,
      `REDUCE(${cell()},SEQUENCE(6),LAMBDA(a,b,MIN(a,${cell()})))`,
      `SCAN(${cell()},A1:A3,LAMBDA(a,b,${random(2) === 0 ? 'a/2' : 'a+b'}))`,
      `SUM(MAP(A1:A4,LAMBDA(v,REDUCE(${random(3)},SEQUENCE(40),LAMBDA(a,b,a+b*N(${cell()}))))))`,
      `GROUPBY(A1:B5,C1:D5,${['SUM', 'MAX', 'COUNTA'][random(3)] ?? 'SUM'},${['', '0', '1', '2', '3'][random(5)] ?? ''},${random(6) - 2},${['', '3', '-4', '{-2,1}'][random(4)] ?? ''},${['', 'A1:A5>1'][random(2)] ?? ''},${random(2)})`,
      `SumTo(${random(9)})+${cell()}`,
      `COUNT(SEQUENCE((${cell()}-0.01)/0.0025))`,
      `SUMIF(${beyond()},"${criterion()}")+COUNTIF(${beyond()},"${criterion()}")`,
      `AVERAGEIF(${beyond()},"${criterion()}")-MAXIFS(A1:J4,A1:J4,"${criterion()}")`,
      `SUMIFS(A${row}:J${row},H${row}:Q${row},"${criterion()}")+COUNTIFS(A1:J3,"${criterion()}",H1:Q3,"")`,
      `COUNTBLANK(${beyond()})+SUMPRODUCT((${beyond()}<>0)*1)+COLUMNS(${beyond()})`,
      `IFERROR(MATCH(0,A${row}:M${row},0),0)+SUM(INDEX(A1:M9,0,${1 + random(9)}))+LARGE(${beyond()},1)`,
      `IFERROR(HLOOKUP(${random(5)},A${row}:M${row + 2},2,FALSE),0)+SUM(OFFSET(A1,${random(4)},${random(9)},3,4))`,
      `Second!${cell()}+Rate`,
      `Twice-${cell()}`,
      `IFERROR(Later,-3)+${cell()}`,
      `SUM(INDIRECT("${random(2) === 0 ? 'Rate' : 'Later'}"))`,
    ]
  return `=${random(3) === 0 ? anyFormula(random) : (all[random(all.length)] ?? '1')}`
}
const content = (random: Random): string | number | boolean | null =>
  random(12) === 0 ? null : random(16) === 0 ? anyValue(random) : random(3) > 0 ? random(12) - 2 : formula(random)
function change(random: Random): RawEdit {
  const on = random(2) === 0 ? 'First' : 'Second',
    row = 1 + random(16),
    column = random(5),
    rows = `${on}!${row}:${row + random(2)}`,
    columns = `${on}!${letter(column)}:${letter(column)}`,
    range = `${on}!${letter(column)}${row}:${letter(column + random(3))}${row + random(3)}`,
    at = `${on}!${letter(random(6))}${1 + random(16)}`,
    rare: readonly RawEdit[] = [
      { edit: 'insertRows', before: `${on}!${row}`, count: 1 + random(2) },
      { edit: 'deleteRows', rows },
      { edit: 'insertColumns', before: `${on}!${letter(column)}`, count: 1 },
      { edit: 'deleteColumns', columns },
      { edit: 'insertCells', range, shift: random(2) === 0 ? 'down' : 'right' },
      { edit: 'deleteCells', range, shift: random(2) === 0 ? 'up' : 'left' },
      { edit: 'moveCells', from: range, to: at, linksMayGo: true },
      { edit: 'copyCells', from: range, to: at, linksMayGo: true },
      { edit: 'setName', name: 'Rate', means: `First!$A$${1 + random(9)}` },
      { edit: 'setName', name: 'Twice', means: `=Rate*${2 + random(3)}` },
      { edit: 'deleteName', name: random(2) === 0 ? 'Later' : 'Unused' },
      { edit: 'setName', name: random(2) === 0 ? 'Later' : 'Unused', means: `=First!$B$${1 + random(9)}+1` },
    ],
    typed: RawEdit = { edit: 'setCells', at, values: [[content(random)]], linksMayGo: true }
  return random(3) === 0 ? (rare[random(rare.length)] ?? typed) : typed
}
const start = (random: Random): readonly RawEdit[] => [
  { edit: 'addSheet', name: 'First' },
  { edit: 'addSheet', name: 'Second' },
  { edit: 'setName', name: 'Rate', means: 'First!$A$1' },
  { edit: 'setName', name: 'Twice', means: '=Rate*2' },
  { edit: 'setName', name: 'Later', means: '=First!$B$2+1' },
  { edit: 'setName', name: 'SumTo', means: '=LAMBDA(n,IF(n<1,0,n+SumTo(n-1)))' },
  ...['First', 'Second'].map((name) => ({
    edit: 'setCells',
    at: `${name}!A1`,
    values: Array.from({ length: 16 }, () => Array.from({ length: 6 }, () => content(random))),
  })),
]
export interface Comparison {
  readonly compared: number
  readonly skipped: number
  readonly refused: number
  readonly taken: Readonly<Record<string, number>>
}
class Stopped extends Error {}
const stoppingAfter = (engine: RustModule, runs: number): RustModule => {
  let left = runs
  return {
    ...engine,
    hasStopped: (error) => error instanceof Stopped,
    start: (host) => {
      const started = engine.start(host),
        run: typeof started.calls.run = (at, most) => {
          if (left-- <= 0) throw new Stopped({ refusal: 'The engine stopped' })
          return started.calls.run(at, most)
        }
      return { ...started, calls: { ...started.calls, run } }
    },
  }
}
const eachStopping = 5,
  mostRefused = 20
export function comparedEngines(engine: RustModule, workbooks: number, first = 1): Comparison {
  const taken: Record<string, number> = {}
  let compared = 0,
    skipped = 0,
    refused = 0
  for (let seed = first; seed <= workbooks; seed++) {
    const random = randomFrom(seed * 7_919),
      one = seed % eachStopping === 0 ? stoppingAfter(engine, random(60)) : engine,
      usual: OpenBook = new OpenArtifact(sheet, sheet.empty('Book')),
      rust: OpenBook = new OpenArtifact(sheetWith(one), sheet.empty('Book')),
      undo: (readonly [Undo, Undo])[] = []
    const compare = (says: string): void => {
      const apart = firstApart(usual.reader, rust.reader) ?? firstApart(rust.reader, usual.reader)
      const isMoving =
        apart !== undefined &&
        (openLists(usual.reader) !== openLists(rust.reader) ||
          isEndless(usual.reader, rust.reader) ||
          isEndless(rust.reader, usual.reader) ||
          !repeatsItself(usual) ||
          staysUnsure(usual, rust, engine))
      if (isMoving) {
        skipped++
        return
      }
      compared++
      if (apart !== undefined) throw new Error(`Workbook ${seed}, after ${says}: ${apart}`)
    }
    const ask = (all: readonly RawEdit[], step: number): boolean => {
      const says = JSON.stringify(all).slice(0, 300),
        one = usual.request(all, contextOf(`s${step}x`), now),
        other = rust.request(all, contextOf(`s${step}x`), now)
      if ('refusal' in one !== 'refusal' in other) throw new Error(`Workbook ${seed}: only one engine takes ${says}`)
      if (!('refusal' in one) && !('refusal' in other)) undo.push([one.undo, other.undo])
      compare(says)
      return !('refusal' in one)
    }
    let typed: RawEdit | undefined
    if (!ask(start(random), 0)) {
      refused++
      continue
    }
    for (let step = 1; step <= edits; step++) {
      const last = undo.length > 1 && random(5) === 0 ? undo.pop() : undefined
      if (last === undefined) {
        const edit = typed !== undefined && random(8) === 0 ? typed : change(random),
          kind = String(edit['edit'])
        typed = kind === 'setCells' ? edit : undefined
        if (ask([edit], step)) taken[kind] = (taken[kind] ?? 0) + 1
        continue
      }
      usual.accept(last[0], now, {}, 'undo')
      rust.accept(last[1], now, {}, 'undo')
      compare('taking an edit back')
    }
  }
  if (refused * mostRefused > workbooks) throw new Error(`${refused} workbooks could not be made`)
  return { compared, skipped, refused, taken }
}
