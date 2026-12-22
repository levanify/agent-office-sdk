import { execFileSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { cpus, loadavg, release } from 'node:os'
import { editedBoard, moveCamera, renderedFrame } from '../src/beside-chat/board-travel.ts'
import { judgeOutline } from '../src/doc-editor/outline-scroll.ts'
import { busy, gapsInSteps } from './frames-judged.mjs'
import { shownWhile } from './shown-by-chrome.mjs'

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim()
function clean() {
  if (git('status', '--porcelain') !== '') throw Error('Commit the Board trial before measuring')
  return git('rev-parse', 'HEAD')
}
const build = clean(),
  run = new Date().toISOString()
const folder = '.local/factory/board-scroll/' + build + '-' + run.replaceAll(':', '-')
const file = 'packages/checks/src/beside-chat/board-scroll.test.ts'
const source = await readFile(file, 'utf8')
const title = /^it\('([^']+\[cap:BO-01\])'/m.exec(source)?.[1]
if (!title) throw Error('Missing BO-01 travel case')
const identity = {
  id: 'BO-01',
  kind: 'performance',
  build,
  run,
  fixture:
    '32 frames, two regions at opposite trillion-unit coordinates, 60 zoom, pan and region change cycles after a saved move',
}
const save = (name, body) =>
  writeFile(folder + '/' + name + '.json', JSON.stringify(body, null, 2) + '\n', { flag: 'wx' })
await mkdir(folder, { recursive: true })
console.log(folder)
const board = await editedBoard()
try {
  const { page } = board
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
    runtime: Bun.version,
    chrome: page.context().browser().version(),
    viewport: page.viewportSize(),
  }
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
    page.evaluate(
      async ([move, check]) => {
        const action = new Function('return ' + move)(),
          read = new Function('return ' + check)()
        const beat = () => new Promise((done) => requestAnimationFrame(done))
        const states = []
        for (let i = 0; i < 20; i++) await beat()
        let last = performance.now()
        for (let i = 0; i < 302; i++) {
          action(i)
          await beat()
          const state = read(i)
          const now = performance.now()
          states.push({ ...state, interval: now - last })
          last = now
        }
        return { states }
      },
      [moveCamera.toString(), renderedFrame.toString()],
    ),
  )
  trace.rendered = measurement.value
  trace.intervals = trace.rendered.states.map((row) => row.interval)
  trace.shown = measurement.shown
  trace.dropped = measurement.dropped
  trace.after = await control()
  trace.loadAfter = loadavg()
  trace.busy = loaded || busy()
  trace.revision = await board.verify()
  trace.result = judgeOutline(trace)
  await save('trace', trace)
  if (clean() !== build || trace.revision !== 2) throw Error('Board or build changed')
  const { verdict, missed, firstPicture, samples, calm } = trace.result
  console.log({ verdict, missed, firstPicture, shown: trace.shown, dropped: trace.dropped, calm })
  if (verdict === 'bad') process.exitCode = 1
  else if (verdict !== 'good' || !calm) process.exitCode = 2
  else await save('measurements', { ...identity, rows: [{ file, title, metric: 'normalScrollDropped', samples }] })
} finally {
  await board.close()
}
