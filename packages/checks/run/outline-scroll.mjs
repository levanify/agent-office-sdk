import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, loadavg, release } from 'node:os'
import { duplicateSections, judgeOutline } from '../src/doc-editor/outline-scroll.ts'
import { Hand } from './doc-editor-hand.mjs'
import { busy, gapsInSteps } from './frames-judged.mjs'
import { servePage } from './sheet-editor-page.mjs'
import { shownWhile } from './shown-by-chrome.mjs'

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim()
const clean = () => {
  if (git('status', '--porcelain') !== '') throw Error('Commit the outline trial before measuring')
  return git('rev-parse', 'HEAD')
}
const build = clean(),
  run = new Date().toISOString()
const folder = '.local/factory/outline-scroll/' + build + '-' + run.replaceAll(':', '-')
const file = 'packages/checks/src/doc-editor/outline-scroll.test.ts'
const source = await readFile(file, 'utf8')
const title = /^it\('([^']+\[cap:DO-16\])'/m.exec(source)?.[1]
if (!title) throw Error('Missing DO-16 scroll case')
const identity = {
  id: 'DO-16',
  kind: 'performance',
  build,
  run,
  fixture: '125-part report with two Sales and Profit sections',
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
  const { page, errors } = await screen.open('long', { width: 1440, height: 900, sharp: 1 })
  trace.chrome = page.context().browser().version()
  trace.viewport = page.viewportSize()
  const hand = new Hand(page)
  await hand.other(duplicateSections())
  await hand.settled()
  await hand.button('Outline')
  const entries = page.locator('.ao-outline .ao-jump')
  if ((await entries.count()) !== 129) throw Error('Expected 129 headings')
  const selected = entries.nth(3)
  if ((await selected.locator('b').textContent()) !== 'Profit') throw Error('Missing second Profit heading')
  await selected.click()
  await hand.settled()
  const valid = async () => (await selected.isVisible()) && (await selected.getAttribute('aria-current')) === 'true'
  if (!(await valid())) throw Error('Could not select the second Profit heading')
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
  trace.selected = await valid()
  trace.errors = errors
  trace.result = judgeOutline(trace)
  await save('trace', trace)
  if (clean() !== build || errors.length > 0 || !trace.selected || trace.end - trace.start !== 302 * 420)
    throw Error('The outline, page, build or scroll distance changed unexpectedly')
  const { verdict, missed, firstPicture, samples, calm } = trace.result
  console.log({ verdict, missed, firstPicture, shown: trace.shown, dropped: trace.dropped, calm })
  if (verdict === 'bad') process.exitCode = 1
  else if (verdict !== 'good' || !calm) process.exitCode = 2
  else await save('measurements', { ...identity, rows: [{ file, title, metric: 'normalScrollDropped', samples }] })
} finally {
  await screen.close()
}
