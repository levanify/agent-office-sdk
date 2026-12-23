import { spawn, spawnSync } from 'node:child_process'
import { z } from 'zod'
import type { Desk, Ended, Papers, Running, Window } from './drive.ts'
import { programs, type Program } from './programs.data.ts'
import { captureFile, closeNamed, isRunning, openNames, windowList } from './scripts.data.ts'

const osascript = '/usr/bin/osascript'
const windows = z.array(z.object({ id: z.number(), title: z.string() }))
function told(script: string, given: readonly string[], language = 'AppleScript'): string {
  const { status, stdout, stderr } = spawnSync(osascript, ['-l', language, '-e', script, ...given], {
    encoding: 'utf8',
    timeout: 25_000,
  })
  if (status !== 0) throw new Error('The Mac did not answer: ' + stderr.trim())
  return stdout.replace(/\n$/, '')
}
export const runs = (program: Program): boolean => told(isRunning, [programs[program].id]) === 'true'
export const windowsOf = (program: Program): readonly Window[] =>
  windows.parse(JSON.parse(told(windowList, [programs[program].owner], 'JavaScript')))

function start(program: Program, papers: Papers, asked: readonly string[]): Running {
  const child = spawn(osascript, [
    '-e',
    captureFile[program],
    papers.source,
    papers.saved,
    papers.printed,
    ...asked,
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
  pause: (milliseconds) => new Promise((done) => setTimeout(done, milliseconds)),
}
