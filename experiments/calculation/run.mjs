// Compares our results with the results Excel saved in every file in test-files/.
// Usage: node run.mjs          everything, under a minute
//        node run.mjs quick    the main comparison only
// Writes results.json, which holds counts only. No names, text or figures from the models.
import { Worker, isMainThread, workerData, parentPort } from 'node:worker_threads'
import fs from 'node:fs'
import crypto from 'node:crypto'

const FILES = new URL('../../test-files/', import.meta.url)

function uniqueFiles() {
  const seen = new Set()
  return fs
    .readdirSync(FILES)
    .filter((name) => name.endsWith('.xlsx') && !name.startsWith('~'))
    .sort()
    .filter((name) => {
      const hash = crypto
        .createHash('md5')
        .update(fs.readFileSync(new URL(name, FILES)))
        .digest('hex')
      return seen.has(hash) ? false : seen.add(hash)
    })
}

if (!isMainThread) {
  const { load, Err } = await import('./load.mjs')
  const { build, opts } = await import('./calc.mjs')
  const { task } = workerData
  if (task.breakFn) opts.breakFn = task.breakFn
  for (const rule of task.without ?? []) opts[rule] = false
  opts.leftovers = !!task.leftovers
  opts.poison = !!task.poison
  opts.far = !!task.far

  /** Excel's number for the day when the file was saved, in the place where it was saved. */
  const dayIn = (time, timeZone) => Math.round(Date.parse(new Intl.DateTimeFormat('en-CA', { timeZone }).format(new Date(time)) + 'T00:00:00Z') / 86400000) + 25569

  const compare = (book) => {
    const r = {
      results: 0,
      copied: 0,
      identical: 0,
      sameTo15Digits: 0,
      sameTo10Digits: 0,
      different: 0,
      errorResults: 0,
      relyOnAddIns: 0,
      relyOnCopied: 0,
      relyOnToday: 0,
      independentDifferent: 0,
      worst: 0,
    }
    for (let i = 1; i < book.n; i++) {
      if (!book.kind[i]) continue
      const ours = book.val[i]
      const excel = book.saved[i]
      r.results++
      if (excel instanceof Err) r.errorResults++
      if (book.taint[i] & 1) r.relyOnAddIns++
      if (book.taint[i] & 2) r.relyOnToday++
      const usesSaved = (book.taint[i] & 17) !== 0 // reads Excel's saved answer, or depends on a cell that does
      if (book.readSaved.has(i)) r.copied++
      else if (usesSaved) r.relyOnCopied++
      const before = r.different
      if (book.readSaved.has(i) && ours === excel) continue // copied, so agreeing proves nothing
      if (ours === excel || (ours instanceof Err && excel instanceof Err && ours.code === excel.code)) r.identical++
      else if (typeof ours === 'number' && typeof excel === 'number') {
        const gap = Math.abs(ours - excel) / Math.max(Math.abs(ours), Math.abs(excel))
        if (gap < 5e-15) r.sameTo15Digits++
        else if (gap < 1e-10) r.sameTo10Digits++
        else r.different++
        if (gap < 1e-10) r.worst = Math.max(r.worst, gap)
      } else r.different++
      if (r.different > before && !usesSaved) r.independentDifferent++
    }
    return r
  }

  const out = []
  for (const [index, name] of uniqueFiles().entries()) {
    const t0 = performance.now()
    const workbook = load(new URL(name, FILES).pathname.replace(/%20/g, ' '))
    const t1 = performance.now()
    workbook.today = dayIn(workbook.savedAt, 'America/New_York')
    if (task.utc) workbook.today = dayIn(workbook.savedAt, 'UTC')
    const book = build(workbook)
    const t2 = performance.now()
    book.recalc(task.fromZero ? 'zero' : 'saved')
    const t3 = performance.now()
    const row = { file: index + 1, deepest: book.maxDepth, uses1904Dates: workbook.date1904 ? 1 : 0, ...compare(book), inLoop: book.cyc.size, relyOnLoop: [...book.taint].filter((x) => x & 4).length }
    if (task.leftovers) row.leftovers = book.leftovers
    if (task.passes) {
      for (let pass = 1; pass < task.passes && row.different > 0; pass++) {
        book.again()
        row.different = compare(book).different
      }
    }
    if (task.timing) {
      const again = []
      for (let k = 0; k < 7; k++) {
        const start = performance.now()
        book.recalc()
        again.push(performance.now() - start)
      }
      const ms = (x) => Math.round(x)
      row.ms = {
        readFile: ms(t1 - t0),
        prepare: ms(t2 - t1),
        firstCalculation: ms(t3 - t2),
        laterCalculation: ms(again.sort((a, b) => a - b)[3]),
      }
    }
    out.push(row)
  }
  parentPort.postMessage(out)
} else {
  const run = (task) =>
    new Promise((resolve, reject) =>
      new Worker(new URL(import.meta.url), {
        workerData: { task },
        resourceLimits: { stackSizeMb: task.stackMb ?? 4, maxOldGenerationSizeMb: 2000 },
      })
        .on('message', resolve)
        .on('error', reject),
    )
  const FUNCTIONS =
    'ABS AVERAGE AVERAGEIF AVERAGEIFS CELL CONCATENATE IF IFERROR INDEX ISERROR ISNUMBER LEFT MATCH MAX MONTH MROUND OFFSET RATE RIGHT ROUND ROUNDDOWN SUM SUMIF SUMIFS SUMPRODUCT TODAY TRANSPOSE VLOOKUP YEAR'.split(' ')
  const total = (rows, key) => rows.reduce((sum, row) => sum + row[key], 0)

  const main = await run({ timing: true }) // alone, so the timings are not disturbed
  console.table(main.map(({ ms, worst, ...row }) => ({ ...row, ...ms })))
  const report = { node: process.version, files: main, totals: {}, controls: {} }
  for (const key of [
    'results',
    'identical',
    'sameTo15Digits',
    'sameTo10Digits',
    'different',
    'errorResults',
    'copied',
    'relyOnAddIns',
    'relyOnCopied',
    'relyOnToday',
    'inLoop',
    'relyOnLoop',
  ])
    report.totals[key] = total(main, key)
  report.totals.deepest = Math.max(...main.map((r) => r.deepest)) // formulas waiting on each other, one inside the next
  report.totals.largestGap = Math.max(...main.map((r) => r.worst))
  console.log(report.totals)

  if (process.argv[2] !== 'quick') {
    // Give every add-in and CELL a wrong saved answer. Only results that rely on one may change.
    const poisoned = await run({ poison: true })
    report.poisoned = { different: total(poisoned, 'different'), differentWithoutUsingASavedAnswer: total(poisoned, 'independentDifferent') }
    report.totals.uses1904Dates = total(main, 'uses1904Dates')
    // How much of a sheet is in use is our own business. A cell filled far away may change no result.
    report.farCell = { different: total(await run({ far: true }), 'different') }
    // A browser gives a worker about 1 MB for calls inside calls.
    report.smallStack = { megabytes: 1, different: total(await run({ stackMb: 1 }), 'different') }
    console.log('A cell filled far away:', report.farCell, ' With 1 MB for calls inside calls:', report.smallStack)
    console.log('Saved answers replaced by wrong ones:', report.poisoned)
    const tasks = [
      ['the date taken in UTC, not where the file was saved', { utc: true }],
      ['every formula starts from zero, one pass', { fromZero: true }],
      ['every formula starts from zero, 100 passes', { fromZero: true, passes: 100 }],
      ['without: text that reads as a number matches a number', { without: ['textCrit'] }],
      ['without: tiny leftovers become zero', { without: ['snap'] }],
      ['without: odd roots of negative numbers', { without: ['roots'] }],
      ['without: old Lotus setting', { without: ['lotus'] }],
      ['without all four rules', { without: ['textCrit', 'snap', 'roots', 'lotus'] }],
      ...FUNCTIONS.map((fn) => [
        `broken on purpose: ${fn}`,
        { breakFn: fn },
      ]),
    ]
    const queue = [...tasks]
    await Promise.all(
      Array.from({ length: 6 }, async () => {
        for (let next; (next = queue.shift());) report.controls[next[0]] = total(await run(next[1]), 'different')
      }),
    )
    report.controls = Object.fromEntries(tasks.map(([name]) => [name, report.controls[name]]))
    const left = (await run({ leftovers: true })).map((row) => row.leftovers)
    report.leftovers = {
      kept: total(left, 'kept'),
      zeroed: total(left, 'zeroed'),
      widestKept: Math.max(...left.map((x) => x.widestKept)),
      narrowestZeroed: Math.min(...left.map((x) => x.narrowestZeroed)),
      files: left.filter((x) => x.kept + x.zeroed).length,
    }
    console.log('Tiny leftovers after a last + or -, in binary places below the larger input:', report.leftovers)
    console.log('Results that differ from Excel:')
    console.table(report.controls)
    fs.writeFileSync(new URL('results.json', import.meta.url), JSON.stringify(report, null, 2) + '\n')
  }
  const silent = Object.entries(report.controls).filter(([, n]) => n === 0).map(([name]) => name)
  if (silent.length) console.log('PROBLEM: these changes were not noticed:', silent)
  const added = ['identical', 'sameTo15Digits', 'sameTo10Digits', 'different', 'copied'].reduce((sum, key) => sum + report.totals[key], 0)
  if (added !== report.totals.results) throw new Error(`The groups add up to ${added}, not ${report.totals.results}`)
  const leaked = report.poisoned?.differentWithoutUsingASavedAnswer ?? 0
  process.exit(report.totals.different === 0 && silent.length === 0 && leaked === 0 && !report.farCell?.different && !report.smallStack?.different ? 0 : 1)
}
