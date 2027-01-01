import { execFileSync } from 'node:child_process'
import { existsSync, mkdtempSync, readdirSync, rmSync, symlinkSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { functionNames } from '../../sheet/src/calculator/function-list.ts'
import { explained, notOpened } from '../src/engines/public-workbooks.data.ts'
import { ExcelAnswers, least, tooFew } from '../src/engines/enough-answers.ts'
import {
  comparedWithExcel,
  comparedWithOldExcel,
  sources,
  unexplained,
  workbooksIn,
} from '../src/engines/public-workbooks.ts'

const tables = await Promise.all(
  ['dates-published', 'excel', 'finance-documented', 'finance-published', 'published', 'statistics-published'].map(
    (f) => import(`../../sheet/src/calculator/${f}-cases.data.ts`),
  ),
)
// node packages/checks/run/functions-public.mjs [NAME ...]    (FOLDER=/another/folder/ for other workbooks)
// Works out the public workbooks in reference/ that Excel saved, and compares with the numbers in them. It ends with 1 when a difference has no explanation. These files are public, so it may print their formulas.
// It also reads the old .xls files. LibreOffice turns their formulas into the new format, and the results come from the old file, where Excel wrote them. At the end it counts the answers from Excel for each function.
const here = fileURLToPath(new URL('../../../reference/', import.meta.url)),
  folders = process.env.FOLDER === undefined ? Object.values(sources).map((s) => here + s) : [process.env.FOLDER],
  wanted = process.argv.slice(2),
  known = new Set(functionNames()),
  count = new Map(),
  shown = [],
  wrong = []
let opened = 0
const answers = new ExcelAnswers(),
  office = '/Applications/LibreOffice.app/Contents/MacOS/soffice'
for (const table of tables.flatMap((t) => Object.values(t))) answers.addTable(table)
function take(book) {
  opened++
  wrong.push(...unexplained(book, explained))
  for (const { functions, is, place, formula, excel, ours } of book.cells) {
    for (const f of functions)
      if (known.has(f) && (wanted.length === 0 || wanted.includes(f))) {
        const row = count.get(f) ?? { same: 0, different: 0, 'not worked out': 0 }
        row[is]++
        count.set(f, row)
        if (is === 'same') answers.add(f, formula, excel)
      }
    if (is !== 'same' && functions.some((f) => wanted.includes(f)))
      shown.push(`${basename(book.name)} ${place} ${formula}: Excel ${excel}, ours ${ours}`)
  }
}
for (const path of (await Promise.all(folders.map(workbooksIn))).flat()) {
  const book = await comparedWithExcel(path)
  if (book === 'not by Excel') continue
  if ('why' in book) {
    if (!notOpened.has(basename(path))) wrong.push(`${path} cannot be opened: ${book.why}`)
    continue
  }
  take(book)
}
async function oldOnes() {
  const all = folders.flatMap((folder) =>
      readdirSync(folder, { recursive: true, encoding: 'utf8' })
        .filter((p) => /\.xls$/i.test(p) && !/(?:^|\/)(?:node_modules|\.git)\/|clusterfuzz/.test(p))
        .map((p) => join(folder, p)),
    ),
    place = mkdtempSync(join(tmpdir(), 'old-'))
  try {
    all.forEach((path, i) => {
      symlinkSync(path, join(place, `${i}.xls`))
    })
    execFileSync(
      office,
      [
        `-env:UserInstallation=file://${join(place, 'profile')}`,
        '--headless',
        '--convert-to',
        'xlsx',
        '--outdir',
        join(place, 'out'),
        ...all.map((_, i) => join(place, `${i}.xls`)),
      ],
      { stdio: 'ignore', timeout: 1_200_000 },
    )
    for (const [i, path] of all.entries()) {
      const made = join(place, 'out', `${i}.xlsx`),
        book = existsSync(made) ? await comparedWithOldExcel(path, made) : 'not opened'
      if (typeof book !== 'string' && 'cells' in book) take(book)
    }
  } finally {
    rmSync(place, { recursive: true, force: true })
  }
}
if (existsSync(office)) await oldOnes()
else console.log('LibreOffice is not here, so the old workbooks were not read')
console.table(Object.fromEntries([...count].sort(([a], [b]) => (a < b ? -1 : 1))))
for (const line of shown.slice(0, Number(process.env.SHOWN ?? 60))) console.log(line)
const names = functionNames().filter((name) => name !== 'QUERY'),
  few = wanted.length > 0 || process.env.FOLDER !== undefined ? [] : tooFew(names, (f) => answers.count(f))
if (wanted.length === 0 || wanted.includes('QUERY')) {
  const { queryCasesFromSqlite, queryCells } = await import('../../sheet/src/calculator/query-cases.data.ts')
  const { resultOfFormula } = await import('../../sheet/src/calculator/worked-workbook.ts')
  const verified = new Set()
  for (const [formula, expected] of queryCasesFromSqlite) {
    if (resultOfFormula(formula, queryCells) === expected) verified.add(formula)
    else wrong.push('QUERY disagreed with SQLite for ' + formula)
  }
  console.log('QUERY extension, ' + verified.size + ' distinct answers verified against SQLite')
  if (verified.size < least('QUERY')) few.push('QUERY needs at least ' + least('QUERY') + ' distinct SQLite answers')
}
if (process.env.COUNTS === 'yes') console.log(names.map((f) => `${f} ${answers.count(f)}/${least(f)}`).join('  '))
for (const line of wrong.slice(0, 60)) console.log(`PROBLEM  ${line}`)
for (const line of few) console.log(`TOO FEW  ${line}`)
console.log(`${opened} workbooks that Excel saved, ${wrong.length} differences without an explanation`)
process.exitCode = wrong.length === 0 && few.length === 0 && opened > 0 ? 0 : 1
