import { isRefusal, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { door, type Tokens } from '../store/together/door.ts'
import { DoorShut, type Database } from '../store/together/transaction.ts'
import { readOutside } from './outside-page.ts'

export type { Tokens }
export interface ConnectedApp { readonly name: string; readonly redirects: readonly string[] }
const Description = z.looseObject({ client_id: z.string(), client_name: z.string().default('An app'), redirect_uris: z.array(z.string()).min(1).max(20), token_endpoint_auth_method: z.string().default('none') }), keeps = 10 * 60_000, mostKept = 500
export interface CodeAsked { readonly arrival: string; readonly confirmed: string; readonly client: string; readonly redirect: string; readonly challenge: string }

const ownComputer: readonly string[] = ['localhost', '127.0.0.1', '[::1]']
const neverAnApp: readonly string[] = ['javascript:', 'data:', 'vbscript:', 'file:', 'blob:', 'about:', 'ftp:', 'ws:', 'wss:']
export function isRedirect(address: string): boolean {
  if (!URL.canParse(address) || address.includes('#') || address.length > 2_000) return false
  const { protocol, hostname, username, password } = new URL(address)
  if (neverAnApp.includes(protocol) || username !== '' || password !== '') return false
  return protocol !== 'http:' || ownComputer.includes(hostname)
}

const withoutPort = (address: string): string => address.replace(/^(http:\/\/(?:localhost|127\.0\.0\.1|\[::1\])):\d+(?=\/|$)/, '$1')
export const goesBackTo = (app: ConnectedApp, redirect: string): boolean => app.redirects.some((r) => withoutPort(r) === withoutPort(redirect))
export const describesItself = (id: string): boolean => id.startsWith('https://') && URL.canParse(id) && new URL(id).href === id && new URL(id).pathname !== '/' && id.length <= 2_000
const named = (name: string): string => (name.trim() === '' ? 'An app' : name.trim().slice(0, 100))

function jsonIn(text: string): unknown { try { return z.unknown().parse(JSON.parse(text)) } catch { return refuse('invalid', 'This is not JSON') } }
export class ConnectedApps {
  readonly #database: Database
  readonly #internalHosts: readonly string[]
  readonly #now: () => Date
  readonly #read = new Map<string, number>()
  constructor(database: Database, internalHosts: readonly string[], now: () => Date) { this.#database = database; this.#internalHosts = internalHosts; this.#now = now }
  async register(name: string, redirects: readonly string[]): Promise<string | Refusal> {
    if (redirects.length === 0 || redirects.length > 10 || !redirects.every(isRedirect)) return refuse('invalid', 'An app needs 1 to 10 addresses to come back to. They begin with https, or point to the same computer')
    const made = await this.#database.atTheDoor((tx) => tx.one(door.registerClient, { name: named(name), redirects }))
    if (made === undefined) throw new Error('The database gave nothing back')
    return made.id
  }
  async described(id: string): Promise<ConnectedApp | Refusal> {
    const now = this.#now().getTime(), known = (this.#read.get(id) ?? 0) > now ? await this.app(id) : undefined
    if (known !== undefined) return known
    const text = await readOutside(new URL(id), this.#internalHosts)
    if (isRefusal(text)) return text
    const read = Description.safeParse(jsonIn(text))
    if (!read.success || read.data.client_id !== id) return refuse('invalid', 'The app describes itself in a way that we cannot read')
    const { client_name: name, redirect_uris: redirects, token_endpoint_auth_method: method } = read.data
    if (method !== 'none') return refuse('unsupported', `The app wants to prove itself with ${method.slice(0, 50)}, and we only know "none" with a code_challenge`)
    if (!redirects.every(isRedirect)) return refuse('invalid', 'The app wants to come back to an address that begins with neither https nor its own name, and is not on the same computer')
    const app = { name: named(name), redirects }
    await this.#database.atTheDoor((tx) => tx.tell(door.knowClient, { address: id, ...app }))
    if (this.#read.size >= mostKept) this.#read.clear()
    this.#read.set(id, now + keeps)
    return app
  }
  app(id: string): Promise<ConnectedApp | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.client, { id })) }
  async code(asked: CodeAsked): Promise<string | Refusal> {
    try {
      const made = await this.#database.atTheDoor((tx) => tx.one(door.makeCode, { ...asked }))
      if (made === undefined) throw new Error('The database gave nothing back')
      return made.key
    } catch (error) {
      if (error instanceof DoorShut && ['changed_since', 'not_allowed'].includes(error.reason)) return refuse('not_allowed', 'This page was used already, or it is too old. Begin again in your app')
      throw error
    }
  }
  async exchange(code: string, client: string, redirect: string, verifier: string): Promise<Tokens | undefined> {
    try { return await this.#database.atTheDoor((tx) => tx.one(door.useCode, { code, client, redirect, verifier })) } catch (error) {
      if (error instanceof DoorShut && error.reason === 'no_session') return undefined
      throw error
    }
  }
  refresh(key: string, client: string): Promise<Tokens | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.refresh, { refresh: key, client })) }
  async end(key: string): Promise<void> { await this.#database.atTheDoor((tx) => tx.tell(door.endRefresh, { key })) }
}
