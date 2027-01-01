import { mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { freshCopy, removeCopy } from './closed/fresh-copy.ts'
import { ownDatabase } from './closed/own-database.ts'
import { must } from './closed/programs.ts'
import { keepsFolder } from './gate/before.ts'
import { someOf, tryDamages, type Tried } from './nightly/damage.ts'
import {
  damagesSince,
  earlierNights,
  inShort,
  isQuiet,
  keepNight,
  reportsOf,
  runStep,
  type Done,
} from './nightly/night.ts'
import { keepAsRelease, lastRelease, whyNoBaseline } from './nightly/last-release.ts'
import { worseThanRelease, type Night } from './nightly/measures.ts'
import { steps } from './nightly/steps.data.ts'
import { today } from './reports/form.ts'

const { values } = parseArgs({
  options: {
    only: { type: 'string' },
    since: { type: 'string' },
    damage: { type: 'string', default: '20' },
    'damage-minutes': { type: 'string', default: '60' },
    list: { type: 'boolean', default: false },
    release: { type: 'boolean', default: false },
  },
})
const only = values.only?.split(','),
  chosen = steps.filter((step) => only === undefined || only.includes(step.name)),
  say = (text: string): void => {
    process.stdout.write(`${text}\n`)
  }
if (values.list) {
  for (const step of steps)
    say(`${step.name.padEnd(22)} ${step.does}${step.needs.length === 0 ? '' : ` (needs ${step.needs.join(', ')})`}`)
  process.exit()
}

const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  day = today(),
  folder = join(keepsFolder(repository), 'nightly', day),
  git = (...args: readonly string[]): Promise<string> => must('git', args, { in: repository })
const commit = (await git('rev-parse', 'HEAD')).trim(),
  unsaved = (await git('status', '--porcelain')).split('\n').filter((line) => line !== '').length,
  earlier = await earlierNights(repository),
  since = values.since ?? earlier.at(-1)?.commit ?? 'HEAD~1',
  quiet = isQuiet()
await mkdir(folder, { recursive: true })

const done: Done[] = []
for (const step of chosen) {
  const one = await runStep(repository, step, folder, day)
  done.push(one)
  say(`${one.state.padEnd(12)} ${step.name}  ${one.minutes} min${one.state === 'not run' ? `  ${one.why}` : ''}`)
}

async function damage(): Promise<readonly Tried[]> {
  const most = Number(values.damage)
  if (most === 0) return []
  const damages = someOf(await damagesSince(repository, since, commit), most, Number(day.replaceAll('-', '')))
  if (damages.length === 0) return []
  const place = await freshCopy({ repository, commit }),
    database = await ownDatabase()
  try {
    return await tryDamages(place, damages, {
      allowed: database === undefined ? {} : { database },
      until: Date.now() + Number(values['damage-minutes']) * 60_000,
      tell: ({ damage: d, noticed }) => {
        say(`${noticed ? 'noticed     ' : 'NOT NOTICED '} ${d.file}:${d.line} ${d.was.slice(0, 40)} became ${d.now}`)
      },
    })
  } finally {
    await database?.stop()
    await removeCopy(place)
  }
}
const tried = await damage(),
  tonight: Night = {
    at: new Date().toISOString(),
    commit,
    quiet: quiet && isQuiet(),
    measures: done.flatMap((d) => [...d.measures]),
  },
  release = await lastRelease(repository),
  slower = [...worseThanRelease(release, tonight), ...(await keepNight(repository, earlier, tonight))],
  paths: string[] = []
for (const report of reportsOf(
  day,
  done,
  slower,
  tried.filter((t) => !t.noticed),
)) {
  const at = join(keepsFolder(repository), 'reports', report.id)
  await mkdir(at, { recursive: true })
  await writeFile(join(at, 'report.json'), `${JSON.stringify(report, undefined, 2)}\n`)
  paths.push(join(at, 'report.json'))
}
const short = inShort({ day, commit, unsaved }, done, slower, tried, paths)
await writeFile(join(folder, 'report.md'), short)
say(`\n${short}`)
say(
  release === undefined
    ? 'There is no release to compare with yet. pnpm nightly --release keeps one'
    : `Compared with the release at ${release.commit.slice(0, 7)} too`,
)
if (values.release) {
  const why = whyNoBaseline({ done, steps, unsaved, quiet: tonight.quiet })
  say(
    why.length === 0
      ? `These measures are now the last release: ${await keepAsRelease(repository, tonight)}. Commit it with the release`
      : `NOT kept as a release: ${why.join('; ')}`,
  )
}
process.exitCode = paths.length === 0 ? 0 : 1
