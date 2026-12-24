import { faultsIn } from '@office/draw'
import { checkPackage, type OfficePackage } from '@office/ooxml'
import { turnsFrom, type Turns } from '../long-runs/turns.ts'
import { nextStep } from './chart-chains.ts'
import { Choices } from './choices.ts'
import { namedParts } from './foreign-parts.ts'
import type { OfficeChart } from './office-charts.ts'
import type { Ran } from './run-chain.ts'
import { runUploadedChain } from './uploaded-chains.ts'
import { chartInFile, type ChartAtWork } from './uploaded-chart.ts'

interface Asked {
  readonly edit: string
  readonly input: object
}
const faultsOf = (work: ChartAtWork, pack: OfficePackage): readonly string[] => {
  const files = work.files()
  return [
    ...faultsIn(files, files.workbook !== undefined),
    ...checkPackage(pack).map((f) => `${f.part} ${f.kind} ${f.place}: ${f.message}`),
  ]
}
function withoutProperties(pack: OfficePackage): OfficePackage {
  const its = pack.copy()
  its.remove(properties)
  return its
}
const strict = 'http://purl.oclc.org/ooxml/'
const properties = 'docProps/core.xml'
const calculated = /<c ([^<>]*?)(?: t="\w+")?><f(?: aca="\w+")?>([^<]*)<\/f><v>[^<]*<\/v><\/c>/g,
  withoutResults = (text: string): string => text.replace(calculated, '<c $1><f>$2</f></c>')
const partsOf = (work: ChartAtWork): string =>
  withoutResults(namedParts(withoutProperties(work.pack())))
    .replace(/<([\w:]+)([^<>]*)><\/\1>/g, '<$1$2/>')
    .replace(/\s+\/>/g, '/>')
    .replace(/<\?xml[^>]*\?>\s*/g, '')
const says = (work: ChartAtWork): string => JSON.stringify(work.says())
const differ = (a: string, b: string): string => {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  return `${a.slice(Math.max(0, i - 160), i + 200)}\n  became\n${b.slice(Math.max(0, i - 160), i + 200)}`
}
function stepOn(c: Choices, work: ChartAtWork, onCells: boolean): Asked {
  for (;;) {
    const { edit, input } = nextStep(c, work.files(), work.name, '', undefined)
    if (
      edit.name !== 'copyChart' &&
      typeof input === 'object' &&
      input !== null &&
      !(onCells && /"data":/.test(JSON.stringify(input)))
    )
      return { edit: edit.name, input }
  }
}
export function runOfficeChain(from: Turns | number, length: number, { where, file, name }: OfficeChart): Ran {
  const turns = turnsFrom(from),
    c = new Choices(turns.next),
    refused: string[] = [],
    undo: (() => unknown)[] = []
  const work = chartInFile[where](file, name),
    start = partsOf(work),
    saidFirst = says(work),
    known = new Set(faultsOf(work, work.pack()))
  const wrong = (why: string): Ran => ({
    steps: undo.length,
    refused,
    wrong: `${why}\n${turns.said.slice(-4).join('\n')}`,
  })
  if (says(work.again()) !== says(work))
    return wrong(
      `It says something else when the file of Office was only saved: ${differ(says(work), says(work.again()))}`,
    )
  for (const _ of turns.steps(length)) {
    const { edit, input } = stepOn(c, work, where === 'sheet'),
      done = work.ask(edit, input)
    turns.say(`${edit} ${JSON.stringify(input)}`)
    if ('refused' in done) {
      refused.push(`${edit}: ${done.message}`)
      continue
    }
    undo.push(done.undo)
    const again = work.again(),
      found = faultsOf(work, work.pack()).find((f) => !known.has(f))
    if (found !== undefined) return wrong(found)
    if (says(again) !== says(work))
      return wrong(`It says something else after saving: ${differ(says(work), says(again))}`)
    const back = faultsOf(again, again.pack()).find((f) => !known.has(f))
    if (back !== undefined) return wrong(`Saved twice: ${back}`)
  }
  const steps = undo.length
  for (const back of undo.toReversed()) {
    const why = back()
    if (why !== undefined) return wrong(`An undo was refused: ${JSON.stringify(why)}`)
  }
  const now = partsOf(work)
  if (start.includes(strict))
    return { steps, refused, wrong: says(work) === saidFirst ? undefined : 'Undo of all steps gave another chart' }
  if (now !== start) return wrong(`Undo of all steps gave something else: ${differ(start, now)}`)
  return { steps, refused, wrong: undefined }
}

const longest = 30,
  places = ['deck', 'text', 'sheet'] as const
export function runHalfFromOffice(
  from: Turns | number,
  charts: readonly OfficeChart[],
): { readonly start: string; readonly ran: Ran } {
  const turns = turnsFrom(from),
    { seed } = turns,
    turn = Math.floor(seed / 2),
    chart = seed % 2 === 1 ? charts[turn % charts.length] : undefined,
    length = 1 + ((seed * 17) % longest)
  return chart === undefined
    ? { start: 'ours', ran: runUploadedChain(turns, length, places[turn % places.length] ?? 'deck') }
    : { start: `${chart.path} ${chart.name}`, ran: runOfficeChain(turns, length, chart) }
}
