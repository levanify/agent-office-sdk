import { atLeast, refuse, roles, type Refusal, type Role } from '@office/core'

export const roleFrom = (rank: number | null | undefined): Role | undefined =>
  rank === null || rank === undefined ? undefined : roles[rank - 1]
export const rankOf = (role: Role): number => roles.indexOf(role) + 1
export const notThere = (): Refusal => refuse('not_found', 'There is nothing with this ID, or you may not open it')
export const needs = (has: Role | undefined, role: Role): Refusal | undefined =>
  has === undefined
    ? notThere()
    : atLeast(has, role)
      ? undefined
      : refuse('not_allowed', `This needs the role ${role}, and you are ${has}`)
interface DraftState {
  readonly mine: boolean
  readonly state: string
}
interface OpensTo {
  readonly opens: boolean
}
export const mayOpenDraft = (
  its: OpensTo | undefined,
  { role }: { readonly role: Role | undefined },
): Refusal | undefined =>
  its?.opens !== true || role === undefined || !atLeast(role, 'editor') ? notThere() : undefined
export function mayChangeDraft({ mine, state }: DraftState): Refusal | undefined {
  if (state === 'merged' || state === 'closed') return refuse('invalid', `This draft was ${state}`)
  return mine ? undefined : refuse('not_allowed', 'Only its author can change a draft')
}
export const onlyPeopleShare = (): Refusal =>
  refuse('not_allowed', 'Only a person can decide who has access, on our own page')
