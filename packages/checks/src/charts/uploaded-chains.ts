import { faultsIn, type Chart } from '@office/draw'
import { checkPackage } from '@office/ooxml'
import type { Recorded } from '@office/core'
import { turnsFrom, type Turns } from '../long-runs/turns.ts'
import { nextStep } from './chart-chains.ts'
import { Choices } from './choices.ts'
import {
  bookOf,
  formulasIn,
  inCells,
  linkedOutside,
  namedParts,
  notesIn,
  outside,
  withNotes,
  withTables,
} from './foreign-parts.ts'
import { linesOf } from './points-of-series.ts'
import { chartIn, type Alter, type ChartAtWork } from './uploaded-chart.ts'

type Where = keyof typeof chartIn
interface Asked {
  readonly edit: string
  readonly input: object
  readonly harmless: boolean
}
export interface UploadedRan {
  readonly steps: number
  readonly both: number
  readonly clashed: number
  readonly refused: readonly string[]
  readonly wrong: string | undefined
}
const rowNames = ['Asia', 'Europe', 'Africa', 'Arctic', 'Oceania', 'America', 'Pacific'] as const,
  seriesNames = ['North', 'South', 'East', 'West'] as const,
  rowKinds = ['column', 'stacked_column', 'bar', 'line', 'area', 'pie', 'doughnut'] as const
const some = <T>(c: Choices, all: readonly T[], least: number): readonly T[] =>
  all
    .map((value) => ({ value, at: c.whole(0, 1_000_000) }))
    .sort((a, b) => a.at - b.at)
    .slice(0, c.whole(least, all.length))
    .map((x) => x.value)
const xmlOf = (work: ChartAtWork): string => {
  const pack = work.pack()
  return pack.text(pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)) ?? '') ?? ''
}
const isLinked = (work: ChartAtWork): boolean => {
  const pack = work.pack()
  return pack.paths.some(
    (p) => /\/charts\/chart[^/]*\.xml$/.test(p) && pack.relations(p).some((r) => r.target === outside && r.external),
  )
}
const texts = (value: unknown): string => JSON.stringify(value)

const labelled = (chart: Chart): readonly { readonly mark: string; readonly row: string }[] => {
  const { plot } = chart.spec,
    names = plot.kind === 'dots' ? [] : (plot.rows.labels.levels[0] ?? []),
    keys = plot.kind === 'dots' ? [] : plot.rows.keys
  return linesOf(chart).flatMap((s) =>
    (s.labels?.points ?? []).flatMap((p) => {
      const said = /"@([A-Za-z]+)"/.exec(texts(p))?.[1]
      return said === undefined
        ? []
        : [{ mark: `${s.name?.text ?? ''}/${said}`, row: String(names[keys.indexOf(p.key)] ?? '') }]
    }),
  )
}
const marksOf = (work: ChartAtWork): readonly string[] => labelled(work.chart()).map((m) => m.mark)
const misplaced = (work: ChartAtWork): string | undefined => {
  const found = labelled(work.chart()).find((m) => m.row !== '' && !m.mark.endsWith(`/${m.row}`))
  return found === undefined ? undefined : `The mark ${found.mark} stands on the row ${found.row}`
}
function table(
  c: Choices,
  rows: readonly string[],
): {
  readonly labels: readonly string[]
  readonly series: readonly { readonly name: string; readonly values: readonly (number | null)[] }[]
} {
  return {
    labels: rows,
    series: some(c, seriesNames, 1).map((name) => ({
      name,
      values: rows.map(() => (c.chance(0.05) ? null : c.whole(1, 500))),
    })),
  }
}

function dataStep(c: Choices, where: Where, turn: number): { readonly input: object; readonly before?: Asked } {
  const { labels, series } = table(c, some(c, rowNames, 2))
  if (where !== 'sheet') return { input: { data: { labels, series } } }
  const top = 60 + 12 * turn,
    to = String.fromCharCode('H'.charCodeAt(0) + series.length)
  return {
    before: {
      edit: 'setCells',
      input: {
        at: `Sheet1!H${top}`,
        values: [
          ['', ...series.map((s) => s.name)],
          ...labels.map((l, i) => [l, ...series.map((s) => s.values[i] ?? null)]),
        ],
      },
      harmless: false,
    },
    input: { data: { range: `Sheet1!H${top}:${to}${top + labels.length}` } },
  }
}
function quietStep(c: Choices, series: string): Asked {
  const [edit, input] = c.one([
    ['setChartText', { title: c.one(['One', 'Two', 'Three']) }],
    ['setChartText', { legend: c.one(['right', 'top', 'bottom']) }],
    ['setAxis', { axis: 'values', most: c.whole(600, 900), gridlines: c.one(['none', 'quiet']) }],
    ['setAxis', { axis: 'labels', turned: c.one([-45, 0]) }],
    ['setChartStyle', { blanks: c.one(['gap', 'zero']) }],
    ['setSeries', { series, colour: c.one(['#1F3864', '#C00000']) }],
    ['setSeries', { series, points: [{ point: 1, colour: '#00B050' }] }],
  ] as const)
  return { edit, input, harmless: true }
}
function chosenStep(c: Choices, work: ChartAtWork, where: Where, turn: number): readonly Asked[] {
  const chart = work.chart(),
    names = linesOf(chart).flatMap((s) => (s.name === undefined ? [] : [s.name.text])),
    [first = '1'] = names,
    series = names[c.whole(0, Math.max(0, names.length - 1))] ?? first,
    rows = chart.spec.plot.kind === 'dots' ? [] : (chart.spec.plot.rows.labels.levels[0] ?? [])
  const row = rows[c.whole(0, Math.max(0, rows.length - 1))],
    at = c.whole(1, 14)
  if (at <= 4 && typeof row === 'string' && row !== '')
    return [
      {
        edit: 'setSeries',
        input: { series, points: [{ point: row, label: `@${row}`, colour: c.one(['#C00000', '#7030A0']) }] },
        harmless: false,
      },
    ]
  if (at <= 6) {
    const made = dataStep(c, where, turn)
    return [
      ...(made.before === undefined ? [] : [made.before]),
      { edit: 'setChartData', input: made.input, harmless: false },
    ]
  }
  if (at === 7)
    return [{ edit: 'setSeries', input: { series: 'all', kind: c.one(rowKinds), mayLose: true }, harmless: false }]
  if (at <= 9) return [quietStep(c, series)]
  if (where === 'sheet' && at <= 12)
    return [
      c.one([
        {
          edit: 'setHidden',
          input: { rows: [`Sheet1!${c.whole(2, 8)}:${c.whole(8, 9)}`], hidden: true },
          harmless: false,
        },
        { edit: 'setHidden', input: { rows: ['Sheet1!1:40'], hidden: false }, harmless: false },
        { edit: 'setHidden', input: { columns: ['Sheet1!C:C'], hidden: c.chance(0.5) }, harmless: false },
        { edit: 'insertRows', input: { before: `Sheet1!${c.whole(2, 24)}`, count: 1 }, harmless: false },
        { edit: 'deleteRows', input: { rows: [`Sheet1!${c.whole(2, 24)}:${c.whole(24, 25)}`] }, harmless: false },
        { edit: 'setCells', input: { at: `Sheet1!B${c.whole(2, 4)}`, values: [[c.whole(1, 99)]] }, harmless: false },
      ]),
    ]
  for (let tries = 0; tries < 20; tries++) {
    const step = nextStep(c, work.files(), work.name, '', undefined),
      said = texts(step.input)
    if (
      !/^(?:copyChart|setChartData)$/.test(step.edit.name) &&
      !/"kind":"(?:scatter|bubble)"|"data"/.test(said) &&
      typeof step.input === 'object' &&
      step.input !== null
    )
      return [{ edit: step.edit.name, input: step.input, harmless: false }]
  }
  return [quietStep(c, series)]
}

function started(c: Choices, where: Where): ChartAtWork {
  const names = some(c, rowNames, 3),
    { labels, series } = table(c, names),
    top = [['', ...series.map((s) => s.name)], ...labels.map((l, i) => [l, ...series.map((s) => s.values[i] ?? null)])]
  const last = String.fromCharCode(65 + series.length),
    made =
      where === 'sheet'
        ? chartIn.sheet()
        : chartIn[where]({
            title: 'Growth',
            kind: c.one(['column', 'line', 'stacked_column', 'bar']),
            data: { labels, series },
          })
  if (where === 'sheet') {
    made.run('setCells', { at: 'Sheet1!A1', values: top })
    made.run('setChartData', { data: { range: `Sheet1!A1:${last}${labels.length + 1}` } })
  }
  const alters: Alter[] = []
  if (c.chance(0.6)) alters.push(withNotes(some(c, where === 'sheet' ? [2, 3, 4, 6] : [1, 2, 3, 4, 5, 6], 1)))
  if (where !== 'sheet') {
    const away = c.chance(0.25)
    if (!away && c.chance(0.4))
      alters.push(
        inCells((text) =>
          text.replace(
            '</sheetData>',
            '<row r="30"><c r="A30"><f>1+1</f><v>2</v></c><c r="F30"><f>SUM(B2:B4)</f><v>7</v></c></row></sheetData>',
          ),
        ),
      )
    if (!away && c.chance(0.4))
      alters.push(
        inCells((text) =>
          text
            .replace(/(<c r="B3"[^>]*>)<v>(\d+)<\/v>/, '$1<f>$2*1</f><v>$2</v>')
            .replace('</worksheet>', ' </worksheet>'),
        ),
      )
    if (!away && c.chance(0.4))
      alters.push(withTables([[`A1:${last}${labels.length + 1}`, ['Label', ...series.map((s) => s.name)]]]))
    if (away) alters.push(linkedOutside)
  }
  return alters.reduce((work, alter) => work.altered(alter), made.again())
}

interface Before {
  readonly notes: readonly string[]
  readonly formulas: readonly string[]
  readonly marks: readonly string[]
  readonly linked: boolean
}
const lookedAt = (work: ChartAtWork): Before => ({
  notes: notesIn(xmlOf(work)),
  formulas: formulasIn(bookOf(work.files())),
  marks: marksOf(work),
  linked: isLinked(work),
})
function wrongIn(work: ChartAtWork, before: Before, harmless: boolean, where: Where): string | undefined {
  const files = work.files(),
    now = lookedAt(work),
    gone = before.formulas.find((f) => !now.formulas.includes(f)),
    pack = work.pack()
  const faults = [...faultsIn(files, files.workbook !== undefined), ...checkPackage(pack).map((f) => texts(f))]
  if (faults.length > 0) return faults.slice(0, 3).join('. ')
  if (gone !== undefined && now.linked === before.linked && (harmless || !gone.startsWith('B3=')))
    return `A formula in the workbook was lost: ${gone}`
  if (harmless && before.linked && !now.linked) return 'The link to the workbook outside was lost'
  if (harmless && texts(now.notes) !== texts(before.notes))
    return `What another program wrote was lost: ${texts(before.notes)} became ${texts(now.notes)}`
  if (harmless && before.marks.some((m) => !now.marks.includes(m)))
    return `A mark was lost: ${texts(before.marks)} became ${texts(now.marks)}`
  const again = work.again()
  if (texts(again.says()) !== texts(work.says()))
    return `It says something else after saving: ${texts(work.says())}\n  became\n${texts(again.says())}`
  if (where !== 'sheet' && texts(marksOf(again)) !== texts(now.marks)) return 'The marks are others after saving'
  return misplaced(work) ?? misplaced(again)
}
const differ = (a: string, b: string): string => {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  return `${a.slice(Math.max(0, i - 160), i + 200)}\n  and\n${b.slice(Math.max(0, i - 160), i + 200)}`
}

export function runUploadedChain(from: Turns | number, length: number, where: Where): UploadedRan {
  const turns = turnsFrom(from),
    c = new Choices(turns.next),
    refused: string[] = [],
    undo: { readonly back: () => unknown; readonly was: string }[] = []
  let work = started(c, where),
    both = 0,
    clashed = 0
  const ended = (why?: string): UploadedRan => ({
    steps: undo.length,
    both,
    clashed,
    refused,
    wrong: why === undefined ? undefined : `${why}\n${turns.said.slice(-5).join('\n')}`,
  })
  const first = wrongIn(work, lookedAt(work), true, where)
  if (first !== undefined) return ended(`At the start: ${first}`)
  for (const i of turns.steps(length)) {
    if (c.chance(0.3)) {
      const edits = [chosenStep(c, work, where, i), chosenStep(c, work, where, i + 1)] as const,
        made = edits.map((all): Recorded | undefined => {
          const twin = work.twin(),
            [only, ...more] = all
          if (only === undefined || more.length > 0) return undefined
          const done = twin.ask(only.edit, only.input)
          return 'refused' in done ? undefined : done.recorded
        }),
        [mine, theirs] = made
      if (mine !== undefined && theirs !== undefined) {
        turns.say(`two at once: ${texts(edits)}`)
        const ways = [
            [mine, theirs],
            [theirs, mine],
          ].map((order) => {
            const twin = work.twin(),
              met = order.map((r) => twin.also(r))
            return { twin, met: met.find((m) => m !== undefined) }
          }),
          [one, other] = ways
        if (one === undefined || other === undefined || one.met !== undefined || other.met !== undefined) clashed++
        else {
          both++
          const a = namedParts(one.twin.pack()),
            b = namedParts(other.twin.pack()),
            why =
              wrongIn(one.twin, lookedAt(one.twin), true, where) ??
              wrongIn(other.twin, lookedAt(other.twin), true, where)
          if (a !== b) return ended(`The two orders end differently: ${differ(a, b)}`)
          if (why !== undefined) return ended(`Two at once: ${why}`)
          if (c.chance(0.5)) {
            work = one.twin
            undo.length = 0
            continue
          }
        }
      }
    }
    for (const { edit, input, harmless } of chosenStep(c, work, where, i)) {
      const before = lookedAt(work),
        was = namedParts(work.pack()),
        done = work.ask(edit, input)
      turns.say(`${edit} ${texts(input)}`)
      if ('refused' in done) {
        refused.push(`${edit}: ${done.refused}: ${done.message}`)
        break
      }
      undo.push({ back: done.undo, was })
      const why = wrongIn(work, before, harmless, where)
      if (why !== undefined) return ended(why)
    }
  }
  const steps = undo.length
  for (const { back, was } of undo.toReversed()) {
    const why = back(),
      now = namedParts(work.pack())
    if (why !== undefined) return ended(`An undo was refused: ${texts(why)}`)
    if (now !== was) return ended(`Undo gave something else: ${differ(was, now)}`)
  }
  return { steps, both, clashed, refused, wrong: undefined }
}
