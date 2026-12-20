import { listOf, PersonId, record, refuse } from '@office/core'
import { z } from 'zod'

export const reference = z.string().min(1).max(256).regex(/\S/).refine(value => value.isWellFormed())
const audience = z.enum(['guest', 'member'])
const epoch = z.int().nonnegative()
export const scope = Object.freeze({ tenant: reference, publication: reference, audience, expires: epoch })
const access = record({
  tenant: reference, publication: reference, audience, subject: PersonId, now: epoch,
  permitted: listOf(audience), credentialRef: reference.optional(),
})
export type PublicationAccess = z.input<typeof access>
export type ResolveAccess = () => PublicationAccess | undefined
interface Publication {
  readonly tenant: string
  readonly publication: string
  readonly audience: z.output<typeof audience>
  readonly expires: number
  readonly subject?: string
  readonly credentialRef?: string
}
export const denied = () => refuse('not_allowed', 'Use an active publication for this audience')
export function recipient(policy: Publication, resolve: ResolveAccess) {
  const current = access.safeParse(resolve())
  if (!current.success) return denied()
  const user = current.data
  if (user.tenant !== policy.tenant || user.publication !== policy.publication || user.audience !== policy.audience ||
    !user.permitted.includes(policy.audience) || user.now >= policy.expires ||
    (policy.subject !== undefined && user.subject !== policy.subject) ||
    (policy.credentialRef !== undefined && user.credentialRef !== policy.credentialRef)) return denied()
  return user.subject
}
