import { Result } from 'effect'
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

export async function principalFor(
  work: Work,
  role: Role,
  via: 'web' | 'agent',
  manages: boolean,
  opened?: Opened,
): Promise<Pick<Guard, 'principal'> | Refusal> {
  const editor = await checkedEditor(work, role, via, manages, opened)
  return isRefusal(editor) ? editor : { principal: boundPrincipal(editor) }
}

export async function checkedEditor(
  work: Work,
  role: Role,
  via: 'web' | 'agent',
  manages: boolean,
  opened?: Opened,
): Promise<BoundEditor | Refusal> {
  const { who, organisation } = work.asking
  const id = readAs(PersonId, who?.person_id)
  if (who === undefined || Result.isFailure(id) || who.only_reads || who.organisation_id !== organisation)
    return refuse('not_allowed', 'A current organization member must make this change')
  const human = via === 'web' && who.kind === 'web'
  if (manages && (!human || role !== 'owner'))
    return refuse('not_allowed', 'Only a file owner acting in person may do this')
  if (opened?.draft !== undefined) {
    if (manages) return refuse('unsupported', 'Change permissions on the live file separately from a draft')
    const main = work.file(opened.row.id, 'main', 'source')
    if ('refused' in main) return main
    if (main.held.file.restrictions() !== opened.held.file.restrictions())
      return refuse('changed_since', 'Permissions changed on the live file. Start a fresh draft')
  }
  return {
    person: id.success,
    role,
    via: human ? 'person' : 'agent',
    ...(manages ? { members: (await work.tx.all(member.active, {})).map((person) => person.person_id) } : {}),
  }
}

export async function reviewingAs(work: Work, main: Opened): Promise<EditPrincipal | Refusal> {
  const who = work.asking.who
  const id = readAs(PersonId, main.agreed?.id ?? who?.person_id)
  if (
    who === undefined ||
    who.organisation_id !== work.asking.organisation ||
    Result.isFailure(id) ||
    main.role === undefined ||
    (main.agreed !== undefined && !(await work.tx.all(member.active, {})).some((p) => p.person_id === id.success))
  )
    return refuse('not_allowed', 'A current file editor must review the proposed changes')
  return {
    person: id.success,
    role: main.role,
    via: main.agreed !== undefined || who.kind === 'web' ? 'person' : 'agent',
    review: true,
    member: (person) => person === id.success,
  }
}
