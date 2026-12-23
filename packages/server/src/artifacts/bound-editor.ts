import type { EditPrincipal } from '@office/core'

export type BoundEditor = Pick<EditPrincipal, 'person' | 'role' | 'via'> & { readonly members?: readonly string[] }

export function boundPrincipal({ person, role, via, members }: BoundEditor): EditPrincipal {
  const active = members === undefined ? undefined : new Set(members)
  return { person, role, via, member: (id) => active?.has(id) ?? id === person }
}
