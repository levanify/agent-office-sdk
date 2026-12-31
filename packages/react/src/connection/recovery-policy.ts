import { Effect } from 'effect'
import type { Role } from '@office/core'
import type { Recovery } from './edit-journal.ts'
import { settled, type Work } from './page-runner.ts'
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
export type OpenStore = (scope: RecoveryScope) => Work<PrivateStore | undefined>

export function privateRecovery(
  options: { readonly server: string; readonly openStore?: OpenStore | undefined },
  pages: PersonPages,
  me: Me,
  active: () => Me | undefined,
  file: string,
  kind: string,
  snapshot: Snapshot,
): Effect.Effect<Recovery | undefined> {
  const { openStore, server } = options
  if (
    openStore === undefined ||
    (kind !== 'document' && kind !== 'spreadsheet') ||
    snapshot.role === 'viewer' ||
    snapshot.signed ||
    me.onlyReads === true
  )
    return Effect.succeed(undefined)
  const { generation, session } = me,
    organisation = me.organisation.id,
    person = me.person.id
  const same = (now: Me | undefined) =>
    now?.person.id === person &&
    now.organisation.id === organisation &&
    now.session === session &&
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
  if (session === undefined || !same(active())) return Effect.succeed(failed)
  const scope: RecoveryScope = {
    service: server,
    organisation,
    person,
    session,
    generation,
    role: snapshot.role,
    file,
    kind,
  }
  return settled(Effect.suspend(() => openStore(scope))).pipe(
    Effect.map((store) => {
      if (store === undefined) return undefined
      let isAllowed = true
      const current = () => isAllowed && same(active())
      const recheck = Effect.map(pages.me, (now) => {
        isAllowed = isAllowed && same(now)
      })
      return { ...store, service: server, organisation, session, generation, current, recheck }
    }),
    Effect.catchTag('Failure', () => Effect.succeed(failed)),
  )
}

export const checkedTicket = (ticket: Work<string>, recovery: Recovery | undefined): Work<string> =>
  recovery?.recheck === undefined ? ticket : Effect.tap(ticket, recovery.recheck)
