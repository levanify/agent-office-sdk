import { Effect } from 'effect'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readPeople } from '@agent-access/client'
import { CannotStart, peopleFrom, type StartOptions } from '@office/server/effect'
import type { Environment } from './environment.ts'
import { outside, type OutsideFailed } from './outside.ts'
import { ifThere, tell } from './run.ts'

const settings = [
  'AGENT_ACCESS_URL',
  'AGENT_ACCESS_ID',
  'AGENT_ACCESS_SECRET',
  'HOST_APP_URL',
  'HOST_APP_SECRET',
  'OWNER_KEY',
] as const
const isHere = (host: string): boolean => ['localhost', '127.0.0.1', '[::1]'].includes(host)

const ownKey = Effect.fn('ownKey')(function* (files: string) {
  const file = join(files, 'owner-key'),
    there = yield* ifThere(() => readFile(file, 'utf8'))
  if (there !== undefined) return there.trim()
  const key = randomBytes(24).toString('base64url')
  yield* outside(() => mkdir(files, { recursive: true }))
  yield* outside(() => writeFile(file, `${key}\n`, { mode: 0o600, flag: 'wx' }))
  return key
})
export const peopleHere = Effect.fn('peopleHere')(function* (
  environment: Environment,
  { address, files }: { readonly address: string; readonly files: StartOptions['files'] },
): Effect.fn.Return<StartOptions['people'], CannotStart | OutsideFailed> {
  const given = Object.fromEntries(
    settings
      .map((name) => [name, environment[name]?.trim()] as const)
      .filter(([, value]) => value !== undefined && value !== ''),
  )
  const isAlone = Object.keys(given).length === 0
  if (isAlone && !isHere(new URL(address).hostname))
    return yield* new CannotStart({
      message:
        'Say who your people are. Set AGENT_ACCESS_URL, AGENT_ACCESS_ID and AGENT_ACCESS_SECRET, or HOST_APP_URL and HOST_APP_SECRET for the application that this is part of, or OWNER_KEY to use it alone',
    })
  if (isAlone && typeof files !== 'string')
    return yield* new CannotStart({
      message:
        'Set OWNER_KEY. It is the key with which you sign in, and has at least 16 characters. A server that keeps its files in a bucket does not make one itself',
    })
  const own = isAlone && typeof files === 'string' ? yield* ownKey(files) : undefined,
    chosen = own === undefined ? given : { OWNER_KEY: own }
  if (own !== undefined) tell(`Only you use this server. Sign in with the owner key: ${own}`)
  return (project) =>
    Effect.flatMap(
      Effect.try({
        try: () => readPeople(chosen, { ...project, project: 'office' }),
        catch: (cause) => new CannotStart({ message: cause instanceof Error ? cause.message : String(cause), cause }),
      }),
      peopleFrom,
    )
})
