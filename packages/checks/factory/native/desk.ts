import { spawn, spawnSync } from 'node:child_process'
import { scheduler } from 'node:timers/promises'
import { Schema } from 'effect'
import type { Asking, Desk, Ended, Papers, Running, Window } from './drive.ts'
import { programs, type Program } from './programs.data.ts'
import { closeNamed, openNames, scriptFor, windowList } from './scripts.ts'

const osascript = '/usr/bin/osascript'
const windows = Schema.Array(Schema.Struct({ id: Schema.Finite, title: Schema.String, layer: Schema.Finite }))
function told(script: string, given: readonly string[], language = 'AppleScript'): string {
  const { status, stdout, stderr } = spawnSync(osascript, ['-l', language, '-e', script, ...given], {
    encoding: 'utf8',
    timeout: 25_000,
  })
  if (status !== 0) throw new Error('The Mac did not answer: ' + stderr.trim())
  return stdout.replace(/\n$/, '')
}
export const windowsOf = (program: Program): readonly Window[] =>
  Schema.decodeUnknownSync(windows)(JSON.parse(told(windowList, [programs[program].owner], 'JavaScript')))

function start(
  program: Program,
  papers: Papers,
  { key, shown, savesInPlace = false, triesProtection = false }: Asking,
): Running {
  const child = spawn(osascript, [
    '-e',
    scriptFor(program, savesInPlace, triesProtection),
    papers.source,
    papers.saved,
    papers.printed,
    key,
    ...shown,
  ])
  const out: Buffer[] = [],
    wrong: Buffer[] = []
  let ended: Ended | undefined
  child.stdout.on('data', (part: Buffer) => out.push(part))
  child.stderr.on('data', (part: Buffer) => wrong.push(part))
  child.on('close', (code) => {
    ended = { code: code ?? 1, out: Buffer.concat(out).toString('utf8'), says: Buffer.concat(wrong).toString('utf8') }
  })
  return { ended: () => ended, stop: () => void child.kill() }
}
export const realDesk: Desk = {
  windows: windowsOf,
  openNames: (program) => told(openNames[program], []).split('\n').filter(Boolean),
  start,
  close: (program, name) => void told(closeNamed[program], [name]),
  now: () => performance.now(),
  pause: (milliseconds) => scheduler.wait(milliseconds),
}
