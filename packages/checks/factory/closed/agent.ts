import { join } from 'node:path'
import type { Place } from './fresh-copy.ts'
import { readIfThere } from './if-there.ts'
import { prompt } from './prepare.ts'
import { run, type Ran } from './programs.ts'

const everyday = ['PATH', 'HOME', 'USER', 'LOGNAME', 'SHELL', 'TERM', 'LANG', 'TMPDIR', 'FACTORY_PLACES'] as const
interface Wanted { readonly command: string; readonly minutes: number; readonly pass: readonly string[] }
export interface Worked { readonly ran: Ran; readonly answer: string }
export async function letAgentWork(place: Place, { command, minutes, pass }: Wanted): Promise<Worked> {
  const env = Object.fromEntries([...everyday, ...pass].flatMap((name) => { const value = process.env[name]; return value === undefined ? [] : [[name, value]] })), ran = await run('/bin/sh', ['-c', command], { in: place.folder, env, minutes, says: prompt })
  return { ran, answer: await readIfThere(join(place.folder, 'given/answer.md')) ?? '' }
}
