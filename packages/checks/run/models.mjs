import { knownModels } from '../src/engines/known-differences.data.ts'
import { comparedWithSaved, notAsKnown } from '../src/engines/compared-with-excel.ts'
import { modelFiles, openedModel } from '../src/engines/model-files.ts'

// node packages/checks/run/models.mjs [number of a model] [--list]
// Opens every test model, works out every formula and compares with what Excel saved. Each difference has to be in the list of known ones, by model, cell and result, and every model of the list has to be there.
// It prints counts, places and hashes only, and nothing from the models. --list prints the entries for the list. Changes at random: long.mjs model-changes --seed 1 --steps 10000
const only = process.argv.slice(2).find((a) => /^\d+$/.test(a)),
  files = modelFiles(),
  rows = [],
  wrong = [],
  kinds = {},
  functions = {},
  total = {}
for (const file of files.filter((f) => only === undefined || String(f.number) === only)) {
  const start = performance.now(),
    book = openedModel(file),
    read = performance.now(),
    { filled, counts, different } = comparedWithSaved(file, book),
    end = performance.now(),
    known = knownModels.get(file.hash)
  rows.push({
    model: file.number,
    filled,
    ...counts,
    read: Math.round(read - start),
    'open and compare': Math.round(end - read),
  })
  for (const { kind, functions: its } of different) {
    kinds[kind] = (kinds[kind] ?? 0) + 1
    for (const f of its) functions[f] = (functions[f] ?? 0) + 1
  }
  if (process.argv.includes('--list'))
    console.log(`  ['${file.hash}', [${different.map((d) => `{ cell: '${d.cell}', ours: '${d.ours}' }`).join(', ')}]],`)
  wrong.push(
    ...(known === undefined ? [`Model ${file.number} is not in the list. Its hash is ${file.hash}`] : []),
    ...notAsKnown(different, known ?? []).map((why) => `Model ${file.number}, ${why}`),
  )
}
if (only === undefined)
  for (const hash of knownModels.keys())
    if (!files.some((f) => f.hash === hash)) wrong.push(`The model ${hash} is not in test-files`)
for (const row of rows)
  for (const [key, n] of Object.entries(row)) if (key !== 'model') total[key] = (total[key] ?? 0) + n
console.table(rows)
console.log('in all', total, '\nkinds of difference', kinds, '\nfunctions in the cells that differ', functions)
for (const line of wrong.slice(0, 60)) console.log(`PROBLEM  ${line}`)
console.log(`${rows.length} models, ${wrong.length} problems`)
process.exitCode = wrong.length === 0 && rows.length > 0 ? 0 : 1
