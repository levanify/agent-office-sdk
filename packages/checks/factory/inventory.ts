import { readFile, writeFile } from 'node:fs/promises'
import { parseArgs } from 'node:util'
import { factsOf } from './inventory/facts.ts'
import { pageOf, statesByFile } from './inventory/page.ts'
import { problemsIn } from './inventory/problems.ts'
import { products } from './inventory/products.ts'
import { codeNow } from './release/all-tests.ts'
import { nativeResults } from './runtime/junit.ts'

const { values } = parseArgs({ options: { page: { type: 'string' }, report: { type: 'string', multiple: true } } }),
  root = process.cwd(),
  facts = factsOf(root),
  problems = problemsIn(products, facts)
if (values.page !== undefined) {
  const reports = await Promise.all((values.report ?? []).map((file) => readFile(file, 'utf8'))),
    results = reports.flatMap((raw) => nativeResults(raw, true).details),
    code = await codeNow(root)
  await writeFile(values.page, pageOf(products, facts, statesByFile(results), code.commit.slice(0, 9)))
}
for (const { name, entries, edits, functions } of products) {
  const open = entries.filter((e) => Object.values(e.without ?? {}).includes('open')).length
  process.stdout.write(
    `${name}: ${entries.length} features, ${edits.length} edits, ${functions.length} functions, ${open} features with an open proof\n`,
  )
}
process.stdout.write(problems.length === 0 ? 'Inventory: no problems\n' : `${problems.join('\n')}\n`)
process.exitCode = problems.length === 0 ? 0 : 1
