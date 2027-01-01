import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { freshCopy, removeCopy, type Place } from '../../factory/closed/fresh-copy.ts'
import { damagesIn, someOf, tryDamages } from '../../factory/nightly/damage.ts'
import { whyNoBaseline } from '../../factory/nightly/last-release.ts'
import { measuresIn, worse, worseThanRelease, type Night } from '../../factory/nightly/measures.ts'
import {
  commandOn,
  damagesSince,
  inShort,
  lacking,
  reportsOf,
  runStep,
  type Done,
} from '../../factory/nightly/night.ts'
import { steps, type Step } from '../../factory/nightly/steps.data.ts'
import { readReport } from '../../factory/reports/form.ts'
import { isThere } from '../../factory/closed/if-there.ts'
import { ourRepository, SmallRepository } from './small-repository.ts'

const line = 'one edit: half under 3.1 ms, 95 of 100 under 5 ms\nthe page: 1,203 kB\n12 cases\n'
const night = (ms: number, kB: number, quiet = true): Night => ({
  at: 'x',
  commit: 'c',
  quiet,
  measures: [
    { name: 'speed: one edit', value: ms, unit: 'ms' },
    { name: 'speed: the page', value: kB, unit: 'kB' },
  ],
})

describe('what gets worse slowly', () => {
  it('M07 reads the measures that a check prints, under a name that stays the same', () => {
    const read = measuresIn('speed', line),
      later = measuresIn('speed', line.replace('3.1', '4.7').replace('1,203', '1,310'))
    expect(read.map((m) => [m.value, m.unit])).toEqual([
      [3.1, 'ms'],
      [5, 'ms'],
      [1203, 'kB'],
    ])
    expect(later.map((m) => m.name)).toEqual(read.map((m) => m.name))
    expect(new Set(read.map((m) => m.name)).size).toBe(3)
  })
  it('M07 names what is slower or larger than on the last nights, and nothing that only shakes a little', () => {
    const earlier = [night(20, 1200), night(22, 1200), night(21, 1201)]
    expect(worse(earlier, night(23, 1205))).toEqual([])
    expect(worse(earlier, night(30, 1300)).map((w) => [w.name, w.was, w.now, w.since])).toEqual([
      ['speed: one edit', 21, 30, 'the last nights'],
      ['speed: the page', 1200, 1300, 'the last nights'],
    ])
  })
  it('M07 notices what grows by a little every night', () => {
    const slow = Array.from({ length: 12 }, (_, i) => night(20, 1200 + i * 20))
    expect(worse(slow, night(20, 1440)).map((w) => [w.name, w.since])).toEqual([['speed: the page', 'the first night']])
  })
  it('M07 compares no times of a busy computer, and still compares sizes', () => {
    expect(worse([night(20, 1200)], night(60, 1400, false)).map((w) => w.unit)).toEqual(['kB'])
    expect(worse([night(20, 1200, false)], night(60, 1200)).map((w) => w.unit)).toEqual([])
  })
  it('M07 compares with the last release too, so that a slow change of many nights is noticed', () => {
    expect(worseThanRelease(night(20, 1200), night(30, 1300)).map((w) => [w.name, w.was, w.now, w.since])).toEqual([
      ['speed: one edit', 20, 30, 'the last release'],
      ['speed: the page', 1200, 1300, 'the last release'],
    ])
    expect([
      worseThanRelease(undefined, night(30, 1300)),
      worseThanRelease(night(20, 1200), night(21, 1201)),
      worseThanRelease(night(20, 1200, false), night(30, 1200)),
    ]).toEqual([[], [], []])
  })
  it('M07 keeps as a release only a whole and quiet night of committed code', () => {
    const one: Step = { name: 'types', does: 'x', command: ['x'], minutes: 1, needs: [] },
      done = (state: Done['state']): readonly Done[] => [{ step: one, state, minutes: 1, why: '', measures: [] }]
    expect(whyNoBaseline({ done: done('passed'), steps: [one], unsaved: 0, quiet: true })).toEqual([])
    expect(
      [
        whyNoBaseline({ done: done('not run'), steps: [one], unsaved: 0, quiet: true }),
        whyNoBaseline({ done: [], steps: [one], unsaved: 0, quiet: true }),
        whyNoBaseline({ done: done('passed'), steps: [one], unsaved: 2, quiet: false }),
      ].map((why) => why.length),
    ).toEqual([1, 1, 2])
  })
})

describe('the nightly run', () => {
  let folder: string
  beforeAll(async () => {
    folder = await mkdtemp(join(tmpdir(), 'night-'))
  })
  afterAll(async () => {
    await rm(folder, { recursive: true, force: true })
  })
  const step = (code: string, more: Partial<Step> = {}): Step => ({
    name: 'tried',
    does: 'It works',
    command: ['-e', code],
    minutes: 1,
    needs: [],
    ...more,
  })

  it('M07 runs only scripts that exist', async () => {
    const missing: string[] = []
    for (const {
      command: [path = ''],
    } of steps)
      if (!(await isThere(join(ourRepository, path)))) missing.push(path)
    expect(missing).toEqual([])
  })
  it('M07 tells passed, failed and not decided apart, and stops a step that takes too long', async () => {
    const run = (code: string, more: Partial<Step> = {}): Promise<Done> =>
      runStep(ourRepository, step(code, more), folder, '2026-12-19')
    expect((await run('')).state).toBe('passed')
    expect(await run('console.log("3 ms"); process.exit(2)', { measures: true })).toMatchObject({
      state: 'not decided',
      measures: [{ value: 3 }],
    })
    expect(await run('setInterval(() => {}, 1000)', { minutes: 0.02 })).toMatchObject({
      state: 'FAILED',
      why: 'It was stopped after 0.02 minutes',
    })
  })
  it('M08 writes no words about a licensed model into a report', async () => {
    const failed = await runStep(
        ourRepository,
        step('console.log(["Revenue of a cli", "ent 48.2 ms"].join("")); process.exit(1)', {
          speaksOfModels: true,
          measures: true,
        }),
        folder,
        '2026-12-19',
      ),
      plain = await runStep(
        ourRepository,
        step('console.log("expected 2 to be 3"); process.exit(1)'),
        folder,
        '2026-12-19',
      ),
      [secret, open] = reportsOf('2026-12-19', [failed, plain], [], [])
    expect(JSON.stringify([secret, failed.measures])).not.toContain('client')
    expect(failed.measures.map((m) => m.value)).toEqual([48.2])
    expect(open?.sender === 'product' ? '' : open?.happened).toContain('expected 2 to be 3')
    expect(await readFile(join(folder, 'tried.log'), 'utf8')).toContain('expected 2 to be 3')
  })
  it('M07 starts each night with seeds of its own, and names them in the report', () => {
    const chains = steps.find((one) => one.name === 'doc-chains'),
      [first, second] = ['2026-12-19', '2026-12-20'].map((day) =>
        chains === undefined ? '' : commandOn(day, chains).join(' '),
      )
    expect([first, second]).toEqual([
      expect.stringContaining('--night 20261219 '),
      expect.stringContaining('--night 20261220 '),
    ])
  })
  it('M07 names what a step lacks, and does not call it passed', async () => {
    expect(await lacking(folder, ['the licensed models', 'the public workbooks'])).toEqual([
      'the licensed models',
      'the public workbooks',
    ])
    expect(await runStep(folder, step('', { needs: ['the licensed models'] }), folder, '2026-12-19')).toMatchObject({
      state: 'not run',
    })
  })
  it('M07 makes a whole report of everything that went wrong, and a short one for a person', () => {
    const failed: Done = { step: step(''), state: 'FAILED', minutes: 1, why: 'x failed', measures: [] },
      slower = worse([night(20, 1200)], night(40, 1200)),
      tried = {
        noticed: false,
        damage: { file: 'packages/sheet/src/a.ts', line: 4, from: 0, to: 1, was: '<', now: '<=' },
      }
    const reports = reportsOf('2026-12-19', [failed], slower, [tried])
    expect(reports.map((report) => readReport(JSON.stringify(report)).sender)).toEqual([
      'nightly run',
      'nightly run',
      'nightly run',
    ])
    expect(
      inShort({ day: '2026-12-19', commit: 'abcdefabcdef', unsaved: 0 }, [failed], slower, [tried], ['r.json']),
    ).toMatch(/FAILED[\s\S]*packages\/sheet\/src\/a\.ts:4[\s\S]*20 ms, now 40 ms[\s\S]*pnpm repair r\.json/)
  })
})

describe('damage done on purpose', () => {
  let small: SmallRepository, place: Place
  beforeAll(async () => {
    small = await SmallRepository.make()
    place = await freshCopy({ repository: small.folder, commit: 'HEAD' })
  }, 60_000)
  afterAll(async () => {
    await removeCopy(place)
    await small.remove()
  })

  it('M07 changes operators, numbers, true and false, and refusals, and no type', async () => {
    const text = "const a = (n: 3): boolean => n < 2_000 && true\nconst b = refuse('invalid', 'No')\n"
    expect((await damagesIn('packages/x/src/a.ts', text)).map((d) => [d.was, d.now])).toEqual([
      ['&&', '||'],
      ['<', '<='],
      ['2_000', '2001'],
      ['true', 'false'],
      ["refuse('invalid', 'No')", 'undefined'],
    ])
  })
  it('M07 picks other places on another night, and none twice', () => {
    const nights = [20261219, 20261220, 20261221].map((seed) =>
      someOf(
        Array.from({ length: 100 }, (_, i) => i),
        20,
        seed,
      ),
    )
    expect(nights.map((chosen) => new Set(chosen).size)).toEqual([20, 20, 20])
    expect(new Set(nights.map(String)).size).toBe(3)
  })
  it('K11 M07 damages only what changed since the last night, and counts no case that would pass whatever the code does', async () => {
    const before = await small.commit({}, 'last night'),
      now = await small.commit(
        {
          'packages/sheet/src/model/share.ts':
            'export const share = (part: number, whole: number): number => part / whole\nexport const half = (n: number): number => n * 2\n',
          'packages/sheet/src/model/share.test.ts':
            "import { expect, it } from 'vitest'\nimport { share } from './share.ts'\nit('N05 divides', () => { expect(share(1, 2)).toBe(0.5) })\n",
          'packages/sheet/src/model/half.test.ts':
            "import { expect, it } from 'vitest'\nimport { half } from './share.ts'\nconst got = half\nit('N05 is itself', () => { expect(got).toBe(half) })\nit('N05 says what it says', () => { expect(half(3)).toBe(half(3)) })\nit('N05 is there', () => { expect(half(3)).toBeDefined() })\n",
        },
        'today',
      )
    const damages = await damagesSince(small.folder, before, now),
      today = await freshCopy({ repository: small.folder, commit: now })
    try {
      expect(damages.map((d) => [d.file, d.line, d.was])).toEqual([
        ['packages/sheet/src/model/share.ts', 1, '/'],
        ['packages/sheet/src/model/share.ts', 2, '*'],
        ['packages/sheet/src/model/share.ts', 2, '2'],
      ])
      expect((await tryDamages(today, damages)).map((t) => t.noticed)).toEqual([true, false, false])
      expect(await readFile(join(today.folder, 'packages/sheet/src/model/share.ts'), 'utf8')).toContain('part / whole')
    } finally {
      await removeCopy(today)
    }
  }, 120_000)
})
