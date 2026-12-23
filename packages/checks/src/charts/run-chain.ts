import {
  faultsIn,
  openChart,
  putChartBack,
  restoreChart,
  saveChart,
  type ChartFiles,
  type WritesCharts,
} from '@office/draw'
import { turnsFrom, type Turns } from '../long-runs/turns.ts'
import { hosts, type ChartHost } from './chart-hosts.ts'
import { writeXml } from '@office/ooxml'
import { isRefusal, type AnyStep } from '@office/core'
import { firstStep, kindsInTurn, nextStep } from './chart-chains.ts'
import { Choices } from './choices.ts'
import { putBack } from './put-back.ts'

const inverses: readonly AnyStep<WritesCharts, WritesCharts>[] = [putChartBack, restoreChart]
const difference = (a: string, b: string): string => {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  return `${a.slice(Math.max(0, i - 120), i + 160)}\n  became\n${b.slice(Math.max(0, i - 120), i + 160)}`
}
const computerWords = /Zod|expected|"code"|undefined|\bnull\b|NaN/
export interface Ran {
  readonly steps: number
  readonly refused: readonly string[]
  readonly wrong: string | undefined
}

export function runChain(
  from: Turns | number,
  length: number,
  seen: (files: ChartFiles, edit: string, host: ChartHost) => void = () => undefined,
  where: keyof typeof hosts = 'shelf',
): Ran {
  const turns = turnsFrom(from),
    c = new Choices(turns.next),
    host = hosts[where](),
    { file, context, snapshot, latest } = host,
    undo: (() => string | undefined)[] = [],
    refused: string[] = []
  const wrong = (why: string): Ran => ({
    steps: undo.length,
    refused,
    wrong: `${why}\n${turns.said.slice(-3).join('\n')}`,
  })
  for (const _ of turns.steps(length)) {
    const still =
        undo.length > 0 && (where === 'workbook' || where === 'document') && c.chance(0.4) ? snapshot() : undefined,
      stirred = still === undefined ? undefined : host.stir(c)
    if (stirred !== undefined) {
      turns.say(stirred.said)
      undo.push(() => {
        stirred.back()
        const now = snapshot()
        return now === still
          ? undefined
          : `Undo of ${stirred.said} gave something else: ${difference(still ?? '', now)}`
      })
      const files = file.charts.files(latest()),
        faults = files === undefined ? ['There is no chart'] : faultsIn(files, false),
        lost = faults[0] ?? host.lost()
      if (lost !== undefined) return wrong(lost)
    }
    const step =
        undo.length === 0
          ? firstStep(c, kindsInTurn(turns.seed), host.on, host.cells)
          : nextStep(c, file.charts.files(latest()), latest(), host.on, host.cells),
      before = snapshot(),
      prepared = step.edit.prepare(file, step.input, context)
    turns.say(`${step.edit.name} ${JSON.stringify(step.input)}`)
    if (snapshot() !== before) return wrong('Looking at an edit changed the file')
    if (isRefusal(prepared)) {
      refused.push(`${step.edit.name}: ${prepared.refused}: ${prepared.message}`)
      if (prepared.message.length < 8 || computerWords.test(prepared.message))
        return wrong(`A refusal that nobody understands: ${prepared.message}`)
      if (undo.length === 0) break
      continue
    }
    const done = prepared.run(file),
      inverse = isRefusal(done) ? undefined : inverses.find((s) => s.name === done.edit)
    if (isRefusal(done) || inverse === undefined) return wrong('An edit that was accepted did not happen')
    const after = snapshot()
    undo.push(() => {
      const again = putBack(inverse, file, done.recorded),
        undone = snapshot(),
        twice = inverses.find((s) => s.name === again.edit)
      if (undone !== before) return `Undo gave something else: ${difference(before, undone)}`
      if (twice === undefined) return 'An undo cannot be undone'
      const last = putBack(twice, file, again.recorded),
        redone = snapshot()
      putBack(inverse, file, last.recorded)
      return redone === after ? undefined : `Redo gave something else: ${difference(after, redone)}`
    })
    const files = file.charts.files(latest())
    if (files === undefined) return wrong('There is no chart')
    const faults = faultsIn(files, host.embedded),
      read = openChart(files)
    if (faults.length > 0) return wrong(faults.join('. '))
    if (read.kind === 'kept') return wrong(`The chart cannot be read back: ${read.why}`)
    const once = writeXml(files.xml, false),
      again = writeXml(saveChart(read.chart, { files, chart: read.chart }).xml, false)
    if (once !== again) return wrong(`It reads back as something else: ${difference(once, again)}`)
    const lost = host.lost()
    if (lost !== undefined) return wrong(lost)
    seen(files, step.edit.name, host)
  }
  const steps = undo.length
  for (const back of undo.toReversed()) {
    const why = back()
    if (why !== undefined) return wrong(why)
  }
  return { steps, refused, wrong: undefined }
}
