import { Effect } from 'effect'
import { randomBytes } from 'node:crypto'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { readPeople } from '@agent-access/client'
import { CannotStart, type StartOptions } from '@office/server'
import { isMissing, tell } from './run.ts'

type Environment = Readonly<Record<string, string | undefined>>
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
    there = yield* readFile(file, 'utf8').catch((error: unknown) => {
      if (isMissing(error)) return undefined
      throw error
    })
  if (there !== undefined) return there.trim()
  const key = randomBytes(24).toString('base64url')
  yield* Effect.promise(() => mkdir(files, { recursive: true }))
  yield* Effect.promise(() => writeFile(file, `${key}\n`, { mode: 0o600, flag: 'wx' }))
  return key
})
export const peopleHere = Effect.fn('peopleHere')(function* (
  environment: Environment,
  { address, files }: { readonly address: string; readonly files: StartOptions['files'] },
) {
  const given = Object.fromEntries(
    settings
      .map((name) => [name, environment[name]?.trim()] as const)
      .filter(([, value]) => value !== undefined && value !== ''),
  )
  const isAlone = Object.keys(given).length === 0
  if (isAlone && !isHere(new URL(address).hostname))
    return yield* new CannotStart({ message: 'Say who your people are. Set AGENT_ACCESS_URL, AGENT_ACCESS_ID and AGENT_ACCESS_SECRET, or HOST_APP_URL and HOST_APP_SECRET for the application that this is part of, or OWNER_KEY to use it alone' }
    )
  if (isAlone && typeof files !== 'string')
    return yield* new CannotStart({ message: 'Set OWNER_KEY. It is the key with which you sign in, and has at least 16 characters. A server that keeps its files in a bucket does not make one itself' }
    )
  const own = isAlone && typeof files === 'string' ? yield* ownKey(files) : undefined,
    chosen = own === undefined ? given : { OWNER_KEY: own }
  if (own !== undefined) tell(`Only you use this server. Sign in with the owner key: ${own}`)
  return (project) => {
    try {
      return readPeople(chosen, { ...project, project: 'office' })
    } catch (error) {
      if (error instanceof Error) throw new CannotStart({ message: error.message, cause: error })
      throw error
    }
  }
})
