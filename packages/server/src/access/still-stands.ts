import { Effect } from 'effect'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { Role } from '@office/core'
import type { Rest, RestsOn } from '../store/sent.ts'
import { stillOpens } from '../store/together/still-opens.ts'
import type { Transaction } from '../store/together/transaction.ts'
import { rankOf } from './roles.ts'

interface Seen {
  readonly row: { readonly id: string }
  readonly role: Role | undefined
  readonly draft: { readonly draft_id: string } | undefined
}
export const restOf = ({ row, role, draft }: Seen): Rest => ({
  id: row.id,
  role: role === 'viewer' || role === 'commenter' ? role : 'editor',
  ...(draft === undefined ? {} : { draft: draft.draft_id }),
})
export const restsOnFiles = (ids: Iterable<string>): RestsOn => [...new Set(ids)].map((id) => ({ id, role: 'viewer' }))
export const stillStands = Effect.fn('stillStands')(function* (
  tx: Transaction,
  rests: RestsOn,
): Effect.fn.Return<boolean, DatabaseTrouble> {
  if (rests.length === 0) return true
  return (
    (yield* tx.one(stillOpens.all, {
      ids: rests.map((r) => r.id),
      drafts: rests.map((r) => r.draft ?? ''),
      roles: rests.map((r) => rankOf(r.role)),
    }))?.open === true
  )
})
