import { PersonId, type Guard, type Role } from '@office/core'

export function localGuard(id: string, role: () => Role): () => Guard {
  const parsed = PersonId.safeParse(id)
  if (!parsed.success) return () => ({})
  const person = parsed.data
  return () => ({ principal: { person, role: role(), via: 'person', member: (other) => other === person } })
}
