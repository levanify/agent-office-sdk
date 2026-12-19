import { spawn } from 'node:child_process'
import { createInterface } from 'node:readline'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import './read-tsx.mjs'
import { findRun, listRuns } from '../src/long-runs/all-runs.ts'
import { makeShorter, playChain } from '../src/long-runs/frame.ts'

// node packages/checks/run/long.mjs <run> [--seed 1] [--steps 10000] [--length 30] [--only 3,9] [--most 5]
// Plays chain after chain, each from its own seed, until the steps are done. A chain that fails is made shorter, and it says how to play the short one again. Without a run it lists them.
const { values, positionals: [name] } = parseArgs({ allowPositionals: true, options: { seed: { type: 'string', default: '1' }, steps: { type: 'string', default: '10000' }, length: { type: 'string' }, only: { type: 'string' }, most: { type: 'string', default: '5' }, 'shorten-minutes': { type: 'string', default: '5' }, inside: { type: 'boolean', default: false } } })
const longest = 600_000, seed = Number(values.seed), steps = Number(values.steps), most = Number(values.most), say = (message) => process.stdout.write(`${JSON.stringify(message)}\n`)
const isWhole = [seed, steps, most].every((n) => Number.isSafeInteger(n) && n >= 0), run = name === undefined ? undefined : await findRun(name)
if (run === undefined || !isWhole) {
  console.log(name === undefined ? 'Say which run:' : isWhole ? `There is no run called ${name}. There are:` : 'Say the seed, the steps and the most failures with whole numbers. The runs are:')
  for (const [known, { says, length, proves }] of Object.entries(await listRuns())) console.log(`  ${known.padEnd(22)} ${proves}  ${says}. ${length} steps in a chain`)
  process.exit(name === undefined ? 0 : 1)
}
const length = Number(values.length ?? run.length), only = values.only?.split(',').map(Number)

async function inside() {
  const opened = await run.opens()
  for (let now = seed, done = 0, failed = 0; done < steps && failed < most; now++) {
    const chain = { seed: now, length }
    say({ begins: now })
    const { wrong, counts, steps: taken } = await playChain(run, opened, chain, only)
    done += Math.max(1, taken.length)
    say({ seed: now, steps: taken.length, counts, wrong })
    if (wrong !== undefined) { failed++; if (only === undefined) say({ seed: now, shorter: await makeShorter(run, opened, chain, Date.now() + Number(values['shorten-minutes']) * 60_000) }) }
    if (only !== undefined) break
  }
  await opened.close?.()
  process.exit(0)
}
async function watch() {
  const told = { chains: 0, steps: 0, wrong: 0, last: seed - 1 }, sums = {}, from = Date.now()
  const command = (at, left) => [...process.execArgv, '--disable-warning=ExperimentalWarning', fileURLToPath(import.meta.url), name, '--inside', '--seed', String(at), '--steps', String(left), '--length', String(length), '--most', String(most - told.wrong), '--shorten-minutes', values['shorten-minutes'], ...(only === undefined ? [] : ['--only', values.only])]
  for (let at = seed, isOver = false; !isOver;) {
    const child = spawn(process.execPath, command(at, steps - told.steps), { stdio: ['ignore', 'pipe', 'inherit'] }), state = { now: at, hung: false, timer: undefined }, ended = new Promise((go) => { child.on('close', go) })
    const wait = () => { clearTimeout(state.timer); state.timer = setTimeout(() => { state.hung = true; child.kill('SIGKILL') }, longest) }
    for (const stop of ['SIGINT', 'SIGTERM']) process.once(stop, () => { child.kill('SIGKILL'); process.exit(1) })
    wait()
    for await (const line of createInterface({ input: child.stdout })) {
      if (!line.startsWith('{"begins"') && !line.startsWith('{"seed"')) { console.log(line); continue }
      const { begins, seed: played, steps: taken, counts = {}, wrong, shorter } = JSON.parse(line)
      wait()
      if (begins !== undefined) { state.now = begins; continue }
      if (shorter !== undefined) {
        console.log(`  ${shorter.steps.length} steps are enough. Play them with: node packages/checks/run/long.mjs ${name} --seed ${played} --length ${length} --only ${shorter.steps.join(',')}\n  ${shorter.said.join('\n  ')}\n  ${shorter.wrong.split('\n').filter((line) => !shorter.said.includes(line)).join('\n').slice(0, 1_500)}\n`)
        continue
      }
      told.chains++; told.steps += taken; told.last = played
      for (const [what, n] of Object.entries(counts)) sums[what] = (sums[what] ?? 0) + n
      if (wrong !== undefined) { told.wrong++; console.log(`${name}, seed ${played}: ${wrong.slice(0, 1_500)}`) }
      if (told.chains % 200 === 0) console.log(`${told.steps} steps, seed ${played}`)
    }
    clearTimeout(state.timer)
    const code = await ended
    isOver = code === 0 || told.wrong >= most
    if (code !== 0 && !(told.wrong >= most)) { told.wrong++; console.log(`${name}, seed ${state.now}: ${state.hung ? `nothing came for ${longest / 60_000} minutes` : `the program ended with ${code}`}`); at = state.now + 1; isOver = only !== undefined || told.wrong >= most }
  }
  console.log(`${name}: ${told.chains} chains with ${told.steps} steps from seed ${seed} to ${told.last}, ${told.wrong} wrong${Object.entries(sums).map(([what, n]) => `, ${what} ${n}`).join('')}, ${Math.round((Date.now() - from) / 1_000)} s. Go on with --seed ${told.last + 1}`)
  process.exitCode = told.wrong === 0 && told.chains > 0 ? 0 : 1
}
await (values.inside ? inside() : watch())
