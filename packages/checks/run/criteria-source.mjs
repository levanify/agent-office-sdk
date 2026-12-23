import { createHash } from 'node:crypto'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { withSourceCriteria } from '../src/engines/named-criteria.ts'
import { comparedWithOldExcel, unexplained } from '../src/engines/public-workbooks.ts'
import { explained } from '../src/engines/public-workbooks.data.ts'

const [source, converted] = process.argv.slice(2)
if (!source || !converted || process.argv.length !== 4)
  throw Error('Supply the public original XLS and its converted XLSX')
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex')
async function compare(path) {
  const result = await comparedWithOldExcel(source, path)
  if (typeof result === 'string') throw Error(result)
  if ('why' in result) throw Error(result.why)
  if (result.cells.length === 0) throw Error('No original Excel answers were compared')
  const faults = unexplained(result, explained)
  const observed = {
    compared: result.cells.length,
    same: result.cells.filter((c) => c.is === 'same').length,
    unexplained: faults,
  }
  return { observed, cells: result.cells }
}
const original = await readFile(source),
  input = await readFile(converted)
const before = await compare(converted)
const { bytes, changes } = withSourceCriteria(original, input)
const directory = await mkdtemp(join(tmpdir(), 'replay-'))
try {
  const temporary = join(directory, 'criteria.xlsx')
  await writeFile(temporary, bytes, { flag: 'wx', mode: 0o600 })
  const after = await compare(temporary)
  const cells = (parts) => parts.map(({ place, excel }) => [place, excel]).sort(([a], [b]) => a.localeCompare(b))
  if (JSON.stringify(cells(before.cells)) !== JSON.stringify(cells(after.cells)))
    throw Error('Different original Excel answers or locations')
  if (hash(await readFile(source)) !== hash(original) || hash(await readFile(converted)) !== hash(input))
    throw Error('An input changed during comparison')
  const originalByPlace = new Map(before.cells.map((c) => [c.place, c]))
  const differences = after.cells.flatMap((c) => {
    const previous = originalByPlace.get(c.place)
    if (!previous) throw Error('Missing original cell')
    return c.is === previous.is && previous.ours === c.ours && previous.formula === c.formula
      ? []
      : [
          {
            place: c.place,
            excel: c.excel,
            converted: previous.ours,
            source: c.ours,
            before: previous.formula,
            after: c.formula,
          },
        ]
  })
  console.log(
    JSON.stringify(
      {
        source: hash(original),
        converted: hash(input),
        replay: hash(bytes),
        changes,
        untouched: before.observed,
        restored: after.observed,
        differences,
      },
      null,
      2,
    ),
  )
  if (changes.length === 0 || before.observed.unexplained.length > 0 || after.observed.unexplained.length > 0)
    process.exitCode = 1
} finally {
  await rm(directory, { recursive: true, force: true })
}
