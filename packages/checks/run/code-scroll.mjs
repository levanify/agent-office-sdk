import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, loadavg, release } from 'node:os'
import { codeWorkload } from '../src/doc-editor/code-scroll.ts'
import { judgeOutline } from '../src/doc-editor/outline-scroll.ts'
import { Hand } from './doc-editor-hand.mjs'
import { busy, gapsInSteps } from './frames-judged.mjs'
import { servePage } from './sheet-editor-page.mjs'
import { shownWhile } from './shown-by-chrome.mjs'

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim()
const clean = () => {
  if (git('status', '--porcelain') !== '') throw Error('Commit the code sample trial before measuring')
  return git('rev-parse', 'HEAD')
}
const build = clean(),
  run = new Date().toISOString()
const folder = '.local/factory/code-scroll/' + build + '-' + run.replaceAll(':', '-')
const file = 'packages/checks/src/doc-editor/code-scroll.test.ts'
const source = await readFile(file, 'utf8')
const title = /^it\('([^']+\[cap:DO-10\])'/m.exec(source)?.[1]
if (!title) throw Error('Missing DO-10 scroll case')
const identity = {
  id: 'DO-10',
  kind: 'performance',
  build,
  run,
  fixture: '128 alternating JSON and plain code samples of 83 lines each',
}
const save = (name, record) =>
  writeFile(folder + '/' + name + '.json', JSON.stringify(record, null, 2) + '\n', { flag: 'wx' })
await mkdir(folder, { recursive: true })
console.log(folder)
const trace = {
  ...identity,
  file,
  title,
  testDigest: createHash('sha256').update(source).digest('hex'),
  os: process.platform,
  kernel: release(),
  arch: process.arch,
  cpu: cpus()[0].model,
  cores: cpus().length,
  runtime: process.version,
}
const screen = await servePage(undefined, 'doc')
try {
  const { page, errors } = await screen.open('empty', { width: 1440, height: 900, sharp: 1 })
  trace.chrome = page.context().browser().version()
  trace.viewport = page.viewportSize()
  const hand = new Hand(page)
  const { samples: paragraphs, edits } = codeWorkload()
  await hand.other(edits)
  await hand.settled()
  const valid = async () => {
    const lines = await hand.texts()
    return paragraphs.every(({ source }, index) => lines[index]?.replaceAll('\v', '\n') === source)
  }
  if (!(await valid())) throw Error('Code sample content changed')
  const scroll = page.locator('.ao-doc-scroll')
  trace.start = await scroll.evaluate((el) => {
    el.scrollTop = 2300
    return el.scrollTop
  })
  await hand.settled()
  const blank = await page.context().newPage()
  async function control() {
    await blank.bringToFront()
    const samples = await gapsInSteps(blank, () => undefined, null)
    await page.bringToFront()
    return samples
  }
  trace.before = await control()
  trace.loadBefore = loadavg()
  const loaded = busy()
  const measurement = await shownWhile(page, () =>
    gapsInSteps(
      page,
      () => {
        document.querySelector('.ao-doc-scroll').scrollTop += 420
      },
      null,
      302,
    ),
  )
  trace.intervals = measurement.value
  trace.shown = measurement.shown
  trace.dropped = measurement.dropped
  trace.end = await scroll.evaluate((el) => el.scrollTop)
  trace.after = await control()
  trace.loadAfter = loadavg()
  trace.busy = loaded || busy()
  trace.literal = await valid()
  trace.errors = errors
  trace.result = judgeOutline(trace)
  await save('trace', trace)
  if (clean() !== build || errors.length > 0 || !trace.literal || trace.end - trace.start !== 302 * 420)
    throw Error('The literal code, page, build or scroll distance changed unexpectedly')
  const { verdict, missed, firstPicture, samples, calm } = trace.result
  console.log({ verdict, missed, firstPicture, shown: trace.shown, dropped: trace.dropped, calm })
  if (verdict === 'bad') process.exitCode = 1
  else if (verdict !== 'good' || !calm) process.exitCode = 2
  else await save('measurements', { ...identity, rows: [{ file, title, metric: 'normalScrollDropped', samples }] })
} finally {
  await screen.close()
}
