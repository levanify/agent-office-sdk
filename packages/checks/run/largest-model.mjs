import { readdirSync, readFileSync } from 'node:fs'
import { cpus, loadavg } from 'node:os'
import { setFlagsFromString } from 'node:v8'
import { runInNewContext } from 'node:vm'
import { OpenArtifact } from '@office/core'
import { readWorkbook, saveSnapshot, sheet, writeWorkbook } from '@office/sheet'
import { startCalculating } from '../../sheet/src/calculator/start-calculating.ts'
import { columnLetters } from '../../sheet/src/model/address.ts'

// bun --no-env-file --no-install packages/checks/run/largest-model.mjs [how many models, the largest first]
// Opens, calculates, edits and saves the largest test models, and compares with the limits of docs/front-end.md and docs/build-units.md. It prints numbers only, and nothing from the models.
// It counts the work of the one thread that calculates, not the time that passed, nor helpers beside it. On a busy computer a number over its limit is "not decided".
const limits = { read: 1_000, calculate: 200, edit: 100, megabytes: 500 }
const folder = new URL('../../../test-files/', import.meta.url),
  count = Number(process.argv[2] ?? 1),
  now = '2026-01-01T00:00:00Z',
  isBusy = (loadavg()[0] ?? 0) > cpus().length / 2
setFlagsFromString('--expose_gc')
const collect = runInNewContext('gc'),
  held = () => {
    collect()
    collect()
    const { heapUsed, external } = process.memoryUsage()
    return (heapUsed + external) / 1e6
  }
const worked = (go) => {
  const from = process.threadCpuUsage(),
    made = go(),
    { user, system } = process.threadCpuUsage(from)
  return [made, (user + system) / 1_000]
}
// What one open and calculated model holds, with nothing else of it alive.
const holds = (bytes) => {
  const before = held(),
    book = readWorkbook(bytes, { title: 'Model', zone: 'UTC' }).book
  startCalculating(book)
  const now = held()
  return book.sheets.length > 0 ? now - before : Number.NaN
}
const ownWork = (go) =>
  Math.min(
    ...[1, 2, 3].map(() => {
      const from = process.threadCpuUsage()
      go()
      return process.threadCpuUsage(from).user / 1_000
    }),
  )
const least = (go) => Math.min(...[1, 2, 3].map(() => worked(go)[1])),
  part = (list, of) => list.toSorted((a, b) => a - b)[Math.ceil(list.length * of) - 1] ?? Number.NaN
const files = readdirSync(folder)
  .filter((name) => name.endsWith('.xlsx') && !name.startsWith('~'))
  .map((name) => ({ bytes: new Uint8Array(readFileSync(new URL(name, folder))) }))
  .map((file) => ({
    ...file,
    cells: readWorkbook(file.bytes, { title: 'Model', zone: 'UTC' }).book.sheets.reduce(
      (sum, s) => sum + [...s.filledRows].reduce((n, [, row]) => n + row.size, 0),
      0,
    ),
  }))
  .toSorted((a, b) => b.cells - a.cells)
const rows = [],
  over = []
for (const { bytes, cells } of files.slice(0, count)) {
  const megabytes = holds(bytes),
    [opened, first] = worked(() => readWorkbook(bytes, { title: 'Model', zone: 'UTC' }).book),
    read = least(() => readWorkbook(bytes, { title: 'Model', zone: 'UTC' })),
    [calculator, start] = worked(() => startCalculating(opened)),
    calculate = least(() =>
      calculator.recalculate({
        touched: { cells: [], everything: true, moved: new Set(), offered: [] },
        now,
        fresh: 'no',
      }),
    ),
    file = new OpenArtifact(sheet, saveSnapshot(opened)),
    own = ownWork(() => readWorkbook(bytes, { title: 'Model', zone: 'UTC' }))
  const inputs = file.reader.sheets.flatMap((s) =>
    [...s.filledRows].flatMap(([row, all]) =>
      [...all].flatMap(([column, cell]) =>
        typeof cell.typed === 'number' && cell.formula === undefined && cell.spilledFrom === undefined
          ? [[s.name, row, column, cell.typed]]
          : [],
      ),
    ),
  )
  let made = 0
  const context = {
      ids: { next: () => `k${(++made).toString(36)}` },
      author: 'u_me',
      now,
      linked: () => undefined,
      upload: () => undefined,
    },
    edits = [],
    backs = [],
    refused = []
  for (let n = 0; n < 100; n++) {
    const [name, row, column, typed] = inputs[(n * 7_919) % inputs.length],
      at = `'${name.replaceAll("'", "''")}'!${columnLetters(column)}${row}`
    const [done, took] = worked(() =>
      file.request([{ edit: 'setCells', at, values: [[typed === 0 ? 1 : typed * 1.1]], linksMayGo: true }], context, {
        now,
        fresh: 'no',
      }),
    )
    if ('refusal' in done) {
      refused.push(done.refusal.refused)
      continue
    }
    edits.push(took)
    backs.push(worked(() => file.takeBack(done))[1])
  }
  const [, save] = worked(() => writeWorkbook(file.reader, { copy: 'full', now })),
    is = { read, calculate, edit: part(edits, 0.95), megabytes }
  rows.push({
    cells,
    inputs: inputs.length,
    'read first': first,
    read,
    'read, without the system': own,
    'calculate first': start,
    calculate,
    'edit, half under': part(edits, 0.5),
    'edit, 95 of 100 under': is.edit,
    'slowest edit': part(edits, 1),
    'take back, 95 of 100 under': part(backs, 0.95),
    refused: refused.length,
    save,
    megabytes,
  })
  for (const [what, limit] of Object.entries(limits))
    if (!(is[what] <= limit)) over.push(`${what} ${is[what].toFixed(0)}, and the limit is ${limit}`)
}
console.table(rows.map((row) => Object.fromEntries(Object.entries(row).map(([what, n]) => [what, Math.round(n)]))))
if (rows.length === 0) over.push('there are no models in test-files')
console.log(
  over.length === 0
    ? 'largest model: inside every limit'
    : `largest model: ${isBusy ? 'not decided, the computer is busy. ' : ''}${over.join('. ')}`,
)
process.exitCode = over.length === 0 ? 0 : isBusy && rows.length > 0 ? 2 : 1
