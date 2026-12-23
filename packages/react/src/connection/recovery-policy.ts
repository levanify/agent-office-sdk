import type { Role } from '@office/core'
import type { Recovery } from './edit-journal.ts'
import { report } from './failure.ts'
import type { Me, PersonPages } from './person-pages.ts'
import type { Snapshot } from './wire.ts'

export interface RecoveryScope {
  readonly service: string
  readonly organisation: string
  readonly person: string
  readonly session: string
  readonly generation: string
  readonly role: Role
  readonly file: string
  readonly kind: 'document' | 'spreadsheet'
}
export type RecoveryPolicy = (scope: RecoveryScope) => Promise<CryptoKey | undefined>
export type PrivateStore = Pick<Recovery, 'read' | 'replace'>
export type OpenStore = (scope: RecoveryScope) => Promise<PrivateStore | undefined>

async function sessionOf(pages: PersonPages) {
  const keys = (await pages.keys()).filter((k) => k.thisOne === true && k.kind === 'web' && k.onlyReads === false)
  return keys.length === 1 ? keys[0]?.id : undefined
}
export async function privateRecovery(
  options: { readonly server: string; readonly openStore?: OpenStore | undefined },
  pages: PersonPages,
  me: Me,
  active: () => Me | undefined,
  file: string,
  kind: string,
  snapshot: Snapshot,
): Promise<Recovery | undefined> {
  const { openStore, server } = options
  if (
    openStore === undefined ||
    (kind !== 'document' && kind !== 'spreadsheet') ||
    snapshot.role === 'viewer' ||
    snapshot.signed ||
    me.onlyReads === true
  )
    return undefined
  const { generation } = me,
    organisation = me.organisation.id,
    person = me.person.id
  const same = (now: Me | undefined) =>
    now?.person.id === person &&
    now.organisation.id === organisation &&
    now.generation === generation &&
    now.onlyReads !== true
  const failed: Recovery = {
    service: server,
    organisation,
    session: '',
    generation,
    current: () => false,
    read: () => undefined,
    replace: () => false,
  }
  try {
    const session = await sessionOf(pages)
    if (session === undefined || !same(active())) return failed
    const store = await openStore({
      service: server,
      organisation,
      person,
      session,
      generation,
      role: snapshot.role,
      file,
      kind,
    })
    if (store === undefined) return undefined
    let allowed = true
    const current = () => allowed && same(active())
    const recheck = async () => {
      const [who, id] = await Promise.all([pages.me(), sessionOf(pages)])
      allowed = allowed && session === id && same(who)
    }
    return { ...store, service: server, organisation, session, generation, current, recheck }
  } catch (error) {
    return report(error, () => failed)
  }
}

export function checkedTicket(ticket: () => Promise<string>, recovery: Recovery | undefined): () => Promise<string> {
  const check = recovery?.recheck
  if (check === undefined) return ticket
  return async () => {
    const next = await ticket()
    await check()
    return next
  }
}
