import { refuse, type Refusal } from '@office/core'
import { door, type Tokens } from '../store/together/door.ts'
import { DoorShut, type Database } from '../store/together/transaction.ts'

export type { Tokens }
export interface ConnectedApp { readonly name: string; readonly redirects: readonly string[] }
export interface CodeAsked { readonly arrival: string; readonly confirmed: string; readonly client: string; readonly redirect: string; readonly challenge: string }

const ownComputer: readonly string[] = ['localhost', '127.0.0.1', '[::1]']
const neverAnApp: readonly string[] = ['javascript:', 'data:', 'vbscript:', 'file:', 'blob:', 'about:', 'ftp:', 'ws:', 'wss:']
export function isRedirect(address: string): boolean {
  if (!URL.canParse(address) || address.includes('#') || address.length > 2_000) return false
  const { protocol, hostname, username, password } = new URL(address)
  if (neverAnApp.includes(protocol) || username !== '' || password !== '') return false
  return protocol !== 'http:' || ownComputer.includes(hostname)
}

export class ConnectedApps {
  readonly #database: Database
  constructor(database: Database) { this.#database = database }
  async register(name: string, redirects: readonly string[]): Promise<string | Refusal> {
    if (redirects.length === 0 || redirects.length > 10 || !redirects.every(isRedirect)) return refuse('invalid', 'An app needs 1 to 10 addresses to come back to. They begin with https, or point to the same computer')
    const made = await this.#database.atTheDoor((tx) => tx.one(door.registerClient, { name: name.trim() === '' ? 'An app' : name.trim().slice(0, 100), redirects }))
    if (made === undefined) throw new Error('The database gave nothing back')
    return made.id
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
  exchange(code: string, client: string, redirect: string, verifier: string): Promise<Tokens | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.useCode, { code, client, redirect, verifier })) }
  refresh(key: string, client: string): Promise<Tokens | undefined> { return this.#database.atTheDoor((tx) => tx.one(door.refresh, { refresh: key, client })) }
  async end(key: string): Promise<void> { await this.#database.atTheDoor((tx) => tx.tell(door.endRefresh, { key })) }
}
