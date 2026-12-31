import { Result } from 'effect'
import { readAs, PersonId, type Guard, type Role } from '@office/core'

export function localGuard(id: string, role: () => Role): () => Guard {
  const parsed = readAs(PersonId, id)
  if (Result.isFailure(parsed)) return () => ({})
  const person = parsed.success
  return () => ({ principal: { person, role: role(), via: 'person', member: (other) => other === person } })
}
