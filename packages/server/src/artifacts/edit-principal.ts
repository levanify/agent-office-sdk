import { PersonId, refuse, type Guard, type Refusal, type Role } from '@office/core'
import { member } from '../store/member.ts'
import type { Work } from './keeper.ts'

export async function principalFor(
  work: Work,
  role: Role,
  via: 'web' | 'agent',
  manages: boolean,
): Promise<Pick<Guard, 'principal'> | Refusal> {
  const { who, organisation } = work.asking
  const id = PersonId.safeParse(who?.person_id)
  if (who === undefined || !id.success || who.only_reads || who.organisation_id !== organisation)
    return refuse('not_allowed', 'A current organization member must make this change')
  const human = via === 'web' && who.kind === 'web'
  if (manages && (!human || role !== 'owner'))
    return refuse('not_allowed', 'Only a file owner acting in person may do this')
  const members = manages
    ? new Set((await work.tx.all(member.active, {})).map((person) => person.person_id))
    : undefined
  return {
    principal: {
      person: id.data,
      role,
      via: human ? 'person' : 'agent',
      member: (person) => members?.has(person) ?? person === id.data,
    },
  }
}
