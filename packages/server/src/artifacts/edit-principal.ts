import type { Trouble } from '../artifacts/trouble.ts'
import { Effect, Result } from 'effect'
import {
  readAs,
  PersonId,
  isRefusal,
  refuse,
  type Guard,
  type EditPrincipal,
  type Refusal,
  type Role,
} from '@office/core'
import { boundPrincipal, type BoundEditor } from './bound-editor.ts'
import { member } from '../store/member.ts'
import type { Opened, Work } from './keeper.ts'

export const principalFor = Effect.fn('principalFor')(function* (
  work: Work,
  role: Role,
  via: 'web' | 'agent',
  manages: boolean,
  opened?: Opened,
): Effect.fn.Return<Pick<Guard, 'principal'> | Refusal, Trouble> {
  const editor = yield* checkedEditor(work, role, via, manages, opened)
  return isRefusal(editor) ? editor : { principal: boundPrincipal(editor) }
})

export const checkedEditor = Effect.fn('checkedEditor')(function* (
  work: Work,
  role: Role,
  via: 'web' | 'agent',
  manages: boolean,
  opened?: Opened,
): Effect.fn.Return<BoundEditor | Refusal, Trouble> {
  const { who, organisation } = work.asking
  const id = readAs(PersonId, who?.person_id)
  if (who === undefined || Result.isFailure(id) || who.only_reads || who.organisation_id !== organisation)
    return refuse('not_allowed', 'A current organization member must make this change')
  const human = via === 'web' && who.kind === 'web'
  if (manages && (!human || role !== 'owner'))
    return refuse('not_allowed', 'Only a file owner acting in person may do this')
  if (opened?.draft !== undefined) {
    if (manages) return refuse('unsupported', 'Change permissions on the live file separately from a draft')
    const main = yield* work.file(opened.row.id, 'main', 'source')
    if ('refused' in main) return main
    if (main.held.file.restrictions() !== opened.held.file.restrictions())
      return refuse('changed_since', 'Permissions changed on the live file. Start a fresh draft')
  }
  return {
    person: id.success,
    role,
    via: human ? 'person' : 'agent',
    ...(manages ? { members: (yield* work.tx.all(member.active, {})).map((person) => person.person_id) } : {}),
  }
})

export const reviewingAs = Effect.fn('reviewingAs')(function* (
  work: Work,
  main: Opened,
): Effect.fn.Return<EditPrincipal | Refusal, Trouble> {
  const who = work.asking.who
  const id = readAs(PersonId, main.agreed?.id ?? who?.person_id)
  if (
    who === undefined ||
    who.organisation_id !== work.asking.organisation ||
    Result.isFailure(id) ||
    main.role === undefined ||
    (main.agreed !== undefined && !(yield* work.tx.all(member.active, {})).some((p) => p.person_id === id.success))
  )
    return refuse('not_allowed', 'A current file editor must review the proposed changes')
  return {
    person: id.success,
    role: main.role,
    via: main.agreed !== undefined || who.kind === 'web' ? 'person' : 'agent',
    review: true,
    member: (person) => person === id.success,
  }
})
