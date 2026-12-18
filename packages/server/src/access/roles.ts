import { atLeast, refuse, roles, type Refusal, type Role } from '@office/core'

export const roleFrom = (rank: number | null | undefined): Role | undefined => (rank === null || rank === undefined ? undefined : roles[rank - 1])
export const rankOf = (role: Role): number => roles.indexOf(role) + 1
export const notThere = (): Refusal => refuse('not_found', 'There is nothing with this ID, or you may not open it')
export const needs = (has: Role | undefined, role: Role): Refusal | undefined => (has === undefined ? notThere() : atLeast(has, role) ? undefined : refuse('not_allowed', `This needs the role ${role}, and you are ${has}`))
