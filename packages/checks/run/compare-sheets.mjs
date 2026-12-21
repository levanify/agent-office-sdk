import { execFileSync } from 'node:child_process'
import { mkdtemp, readdir, realpath, rm, symlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { servePage } from './sheet-editor-page.mjs'

const things = { small: 'A small model', large: '100,000 cells', busy: '100,000 cells with rules and charts' }
const versions = {
  ours: undefined,
  same: undefined,
  everywhere: {
    file: 'grid-paint.ts',
    from: 'paintHeads(context, view, panes)',
    to: 'paintHeads(context, view, panes)\n    drawnAgain(() => { for (const pane of panes.list) within(context, pane.frame, () => { paintChoice(context, view, panes, pane) }) })',
    end: 'function drawnAgain(once) { const until = performance.now() + 0.9; while (performance.now() < until) once() }',
  },
  charts: {
    file: 'layout/drawn-objects.ts',
    from: 'const made = this.#make(drawing, frame)',
    to: 'chartTwice(() => this.#make(drawing, frame))\n    const made = this.#make(drawing, frame)',
    end: 'function chartTwice(make) { make(); make() }',
  },
}
async function mainBranch() {
  const root = fileURLToPath(new URL('../../../', import.meta.url)),
    folder = `${await realpath(await mkdtemp(join(tmpdir(), 'sheet-main-')))}/`,
    archive = join(folder, 'main.tar')
  execFileSync('git', ['archive', '--format=tar', '-o', archive, 'main', 'packages'], {
    cwd: root,
    stdio: ['ignore', 'ignore', 'pipe'],
  })
  execFileSync('tar', ['-xf', archive, '-C', folder])
  await symlink(join(root, 'node_modules'), join(folder, 'node_modules'))
  for (const name of await readdir(join(folder, 'packages')))
    if ((await readdir(join(root, 'packages', name)).catch(() => [])).includes('node_modules'))
      await symlink(join(root, 'packages', name, 'node_modules'), join(folder, 'packages', name, 'node_modules'))
  return folder
}
export async function compareSheets({ test, judged, half }) {
  console.log('The same work in two versions, in turns')
  const main = await mainBranch(),
    all = await Promise.all(
      [...Object.entries(versions), ['main', undefined]].map(async ([name, mistake]) => [
        name,
        await servePage(mistake, 'sheet', { readable: true, ...(name === 'main' ? { at: main } : {}) }),
      ]),
    )
  try {
    const pages = {},
      builds = new Map(all)
    const browsers = new Set()
    const active = () => [...browsers].reduce((sum, browser) => sum + browser.contexts().length, 0)
    async function open(served, what) {
      const { page, close } = await served.open(what, { width: 1440, height: 900, sharp: 1 })
      try {
        browsers.add(page.context().browser())
        if (active() > 2) throw Error('R08 has more than two live Chrome contexts')
        const cdp = await page.context().newCDPSession(page)
        await cdp.send('Performance.enable')
        return { page, cdp, close }
      } catch (error) {
        await close()
        throw error
      }
    }
    for (const [name, served] of builds) {
      pages[name] = {}
      for (const what of Object.keys(things)) pages[name][what] = await open(served, what)
    }
    const go = async ({ page, cdp }) => {
      const now = async () =>
          (await cdp.send('Performance.getMetrics')).metrics.find((m) => m.name === 'TaskDuration').value,
        before = await now()
      await page.evaluate(async () => {
        const el = document.querySelector('.ao-grid-scroll'),
          { name } = globalThis.host.view().reader.sheets[0],
          frame = () => new Promise((then) => requestAnimationFrame(then))
        for (let i = 0; i < 24; i++) {
          el.scrollTop = (i % 12) * 60
          if (i % 4 === 0)
            globalThis.host.other([{ edit: 'setCells', at: `${name}!D6`, values: [[i + Math.random()]] }])
          await frame()
        }
      })
      return ((await now()) - before) * 1_000
    }
    async function compare(a, b, rounds = 24) {
      const took = [[], []]
      await go(a)
      await go(b)
      for (let i = 0; i < rounds; i++) for (const k of i % 2 === 0 ? [0, 1] : [1, 0]) took[k].push(await go([a, b][k]))
      const [old, now] = took
      let wins = 0
      for (const x of old) for (const y of now) wins += y > x ? 1 : y === x ? 0.5 : 0
      const z = (wins - (rounds * rounds) / 2) / Math.sqrt((rounds * rounds * (2 * rounds + 1)) / 12),
        more = half(now) / half(old) - 1
      return { more, worse: z > 3 && more > 0.05 }
    }
    async function profile(name, what) {
      const one = await open(builds.get(name), what)
      try {
        await go(one)
        return await samples(one)
      } finally {
        await one.close()
      }
    }
    async function samples(one) {
      await one.cdp.send('Profiler.enable')
      await one.cdp.send('Profiler.setSamplingInterval', { interval: 200 })
      await one.cdp.send('Profiler.start')
      for (let i = 0; i < 3; i++) await go(one)
      const { profile: made } = await one.cdp.send('Profiler.stop'),
        byId = new Map(made.nodes.map((n) => [n.id, n])),
        under = new Map(),
        total = {}
      const walk = (n, above) => {
        const names = n.callFrame.url === '' ? above : new Set([...above, n.callFrame.functionName || '(no name)'])
        under.set(n.id, names)
        for (const c of n.children ?? []) walk(byId.get(c), names)
      }
      walk(made.nodes[0], new Set())
      made.samples.forEach((id, i) => {
        for (const name of under.get(id)) total[name] = (total[name] ?? 0) + made.timeDeltas[i] / 1_000
      })
      return total
    }
    const percent = (n) => `${n >= 0 ? '+' : ''}${(n * 100).toFixed(0)}%`,
      against = async (name) => {
        const found = {}
        for (const what of Object.keys(things)) found[what] = await compare(pages.ours[what], pages[name][what])
        return found
      },
      said = (found) =>
        Object.entries(found)
          .map(([what, { more }]) => `${things[what]} ${percent(more)}`)
          .join(', ')
    const grew = async (name, what) => {
      const a = await profile('ours', what),
        b = await profile(name, what)
      return Object.entries(b)
        .filter(([n]) => a[n] === undefined || b[n] > a[n] * 1.3)
        .map(([n, ms]) => [n, ms - (a[n] ?? 0)])
        .sort((x, y) => y[1] - x[1])
        .slice(0, 8)
    }
    const again = await against('same')
    judged(
      Object.values(again).every((r) => !r.worse),
      `The same version against itself is not called slower: ${said(again)}`,
    )
    const since = {}
    for (const what of Object.keys(things)) since[what] = await compare(pages.main[what], pages.ours[what])
    judged(
      Object.values(since).every((r) => !r.worse),
      `These files are not slower than the main branch: ${said(since)}`,
    )
    const every = await against('everywhere')
    judged(
      Object.values(every).every((r) => r.worse),
      `A picture that takes a little longer is noticed in every kind of file: ${said(every)}`,
    )
    const cause = await grew('everywhere', 'large')
    test(
      cause.some(([name]) => name === 'drawnAgain'),
      `What grew most: ${cause.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`,
    )
    const only = await against('charts')
    judged(
      only.busy.worse && !only.small.worse && !only.large.worse,
      `A chart that is made three times is noticed, and only in the file with charts: ${said(only)}`,
    )
    const chart = await grew('charts', 'busy')
    test(
      chart.some(([name]) => name === 'chartTwice'),
      `What grew most: ${chart.map(([name, ms]) => `${name} +${ms.toFixed(0)} ms`).join(', ')}`,
    )
    test(active() === 0, 'Each comparison and CPU profile has closed its Chrome contexts')
  } finally {
    for (const [, served] of all) await served.close()
    await rm(main, { recursive: true, force: true })
  }
}
