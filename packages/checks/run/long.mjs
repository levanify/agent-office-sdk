import { spawn } from 'node:child_process'
import { createInterface } from 'node:readline'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { findRuns, listRuns } from '../src/long-runs/all-runs.ts'
import { makeShorter, playChain } from '../src/long-runs/frame.ts'
import { isKnown } from '../src/long-runs/known-faults.ts'

// bun --no-env-file --no-install packages/checks/run/long.mjs <run>... [--seed 1] [--steps 10000 | --chains 1000] [--length 30] [--only 3,9] [--most 5] [--night 20261219]
// Plays chain after chain, each from its own seed, until the steps or the chains are done. A chain that fails is made shorter, and it says how to play the short one again.
// `sheet`, `deck`, `doc`, `chart`, `merge`, `model` and `server` mean every run of that group. Without a run it lists them.
// A fault of docs/known-gaps.md is counted as known, and not as wrong, only in its own chain, and only while it says the same. Played with --only it is wrong.
// --night takes a day and begins at a seed of its own, 10,000 after that of the day before, so that each night plays new chains.
const { values, positionals } = parseArgs({
  allowPositionals: true,
  options: {
    seed: { type: 'string' },
    night: { type: 'string' },
    steps: { type: 'string' },
    chains: { type: 'string' },
    length: { type: 'string' },
    only: { type: 'string' },
    most: { type: 'string', default: '5' },
    'shorten-minutes': { type: 'string', default: '5' },
    inside: { type: 'boolean', default: false },
  },
})
const dayOf = (day) =>
  Math.round(
    (Date.UTC(Number(day.slice(0, 4)), Number(day.slice(4, 6)) - 1, Number(day.slice(6, 8))) - Date.UTC(2026, 0, 1)) /
      86_400_000,
  )
const longest = 600,
  seed = values.night === undefined ? Number(values.seed ?? 1) : dayOf(values.night) * 10_000,
  most = Number(values.most),
  chains = Number(values.chains ?? Number.MAX_SAFE_INTEGER),
  steps = Number(values.steps ?? (values.chains === undefined ? 10_000 : Number.MAX_SAFE_INTEGER)),
  only = values.only?.split(',').map(Number)
const say = (message) => process.stdout.write(`${JSON.stringify(message)}\n`),
  isWhole = [seed, steps, chains, most].every((n) => Number.isSafeInteger(n) && n >= 0)

const known = (name, length, at, wrong) => only === undefined && wrong !== undefined && isKnown(name, at, length, wrong)
async function inside(name, run, length) {
  const opened = await run.opens()
  for (let now = seed, done = 0, failed = 0; done < steps && failed < most && now - seed < chains; now++) {
    const chain = { seed: now, length }
    say({ begins: now })
    const { wrong, counts, steps: taken } = await playChain(run, opened, chain, only)
    done += Math.max(1, taken.length)
    say({ seed: now, steps: taken.length, counts, wrong })
    if (wrong !== undefined && !known(name, length, now, wrong)) {
      failed++
      if (only === undefined)
        say({
          seed: now,
          shorter:
            (await makeShorter(run, opened, chain, Date.now() + Number(values['shorten-minutes']) * 60_000)) ?? null,
        })
    }
    if (only !== undefined) break
  }
  await opened.close?.()
  say({ seed: 0, worked: process.cpuUsage().user / 1e6 })
  process.exit(0)
}
async function watch(name, run, length) {
  const told = { chains: 0, steps: 0, wrong: 0, known: 0, last: seed - 1, worked: 0, spoke: Date.now() },
    sums = {},
    from = Date.now()
  const sofar = () =>
    `${name}: ${told.chains} chains with ${told.steps} steps from seed ${seed} to ${told.last}, ${told.wrong} wrong${told.known === 0 ? '' : `, ${told.known} known`}${Object.entries(
      sums,
    )
      .map(([what, n]) => `, ${what} ${n}`)
      .join(
        '',
      )}, ${Math.round((Date.now() - from) / 1_000)} s, ${Math.round(told.worked)} s of work. Go on with --seed ${told.last + 1}`
  const command = (at) => [
    '--no-env-file',
    '--no-install',
    fileURLToPath(import.meta.url),
    name,
    '--inside',
    '--seed',
    String(at),
    '--steps',
    String(steps - told.steps),
    '--chains',
    String(chains - (at - seed)),
    '--length',
    String(length),
    '--most',
    String(most - told.wrong),
    '--shorten-minutes',
    values['shorten-minutes'],
    ...(only === undefined ? [] : ['--only', values.only]),
  ]
  for (let at = seed, isOver = false; !isOver;) {
    const child = spawn(process.execPath, command(at), { stdio: ['ignore', 'pipe', 'inherit'] }),
      state = { now: at, hung: 0, timer: undefined },
      ended = new Promise((go) => {
        child.on('close', go)
      }),
      stops = () => {
        child.kill('SIGKILL')
        console.log(`Stopped. ${sofar()}`)
        process.exit(1)
      }
    const wait = (seconds) => {
      clearTimeout(state.timer)
      state.timer = setTimeout(() => {
        state.hung = seconds
        child.kill('SIGKILL')
      }, seconds * 1_000)
    }
    for (const stop of ['SIGINT', 'SIGTERM']) process.on(stop, stops)
    wait(longest)
    for await (const line of createInterface({ input: child.stdout })) {
      if (!line.startsWith('{"begins"') && !line.startsWith('{"seed"')) {
        console.log(line)
        continue
      }
      const { begins, seed: played, steps: taken, counts = {}, wrong, shorter, worked } = JSON.parse(line)
      wait(begins === undefined ? longest : (run.seconds ?? longest))
      if (worked !== undefined) {
        told.worked += worked
        continue
      }
      if (begins !== undefined) {
        state.now = begins
        continue
      }
      if (shorter === null) {
        console.log(
          '  It did not come again when it was played once more, so it depends on what happens at the same time. Play this seed several times',
        )
        continue
      }
      if (shorter !== undefined) {
        console.log(
          `  ${shorter.steps.length} steps are enough. Play them with: bun --no-env-file --no-install packages/checks/run/long.mjs ${name} --seed ${played} --length ${length} --only ${shorter.steps.join(',')}\n  ${shorter.said.join('\n  ')}\n  ${shorter.wrong
            .split('\n')
            .filter((part) => !shorter.said.includes(part))
            .join('\n')
            .slice(0, 1_500)}\n`,
        )
        continue
      }
      told.chains++
      told.steps += taken
      told.last = played
      for (const [what, n] of Object.entries(counts)) sums[what] = (sums[what] ?? 0) + n
      if (known(name, length, played, wrong)) {
        told.known++
        console.log(`${name}, seed ${played}: known, see docs/known-gaps.md`)
      } else if (wrong !== undefined) {
        told.wrong++
        console.log(`${name}, seed ${played}: ${wrong.slice(0, 1_500)}`)
      }
      if (Date.now() - told.spoke > 120_000) {
        told.spoke = Date.now()
        console.log(`${told.steps} steps, seed ${played}, ${told.wrong} wrong`)
      }
    }
    clearTimeout(state.timer)
    const code = await ended
    for (const stop of ['SIGINT', 'SIGTERM']) process.off(stop, stops)
    isOver = code === 0
    if (code === 0) continue
    told.wrong++
    told.last = state.now
    console.log(
      `${name}, seed ${state.now}: ${state.hung > 0 ? `nothing came for ${state.hung} seconds` : `the program ended with ${code}`}`,
    )
    at = state.now + 1
    isOver =
      (told.chains === 0 && state.now === seed && state.hung === 0) ||
      only !== undefined ||
      told.wrong >= most ||
      at - seed >= chains
  }
  console.log(sofar())
  return told.wrong === 0 && told.chains > 0
}

const asked = await Promise.all(positionals.map(findRuns)),
  missing = positionals.filter((_, i) => Object.keys(asked[i]).length === 0)
if (positionals.length === 0) {
  console.log('Say which run:')
  for (const [known, { says, length, proves }] of Object.entries(await listRuns()))
    console.log(`  ${known.padEnd(22)} ${proves}  ${says}. ${length} steps in a chain`)
  process.exit(0)
}
if (missing.length > 0 || !isWhole) {
  console.log(
    missing.length > 0
      ? `There is no run called ${missing.join(' or ')}. Without a name it lists them`
      : 'Say the seed, the steps, the chains and the most failures with whole numbers',
  )
  process.exit(1)
}
const results = []
for (const [name, run] of asked.flatMap((group) => Object.entries(group))) {
  const length = Number(values.length ?? run.length)
  if (values.inside) await inside(name, run, length)
  else results.push(await watch(name, run, length))
}
process.exitCode = results.every(Boolean) ? 0 : 1
