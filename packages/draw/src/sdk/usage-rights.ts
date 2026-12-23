import { refuse, type Refusal } from '@office/core'
import type { FileProtection, ProtectionRequest } from './protected-office.ts'

export interface UsageRights {
  readonly edit: boolean
  readonly export: boolean
}
export type UsagePolicy = readonly { readonly recipient: string; readonly rights: UsageRights }[]
export type PolicyUse = { readonly policy: UsagePolicy } | { readonly keep: Uint8Array }
export interface UsageRightsProvider {
  readonly of: (file: Uint8Array, request: ProtectionRequest) => Promise<UsageRights | undefined>
  readonly lock: (file: Uint8Array, request: ProtectionRequest, use: PolicyUse) => Promise<Uint8Array | Refusal>
}
export const everyRight: Readonly<UsageRights> = { edit: true, export: true }
export const sameRights = (a: UsageRights, b: UsageRights): boolean => a.edit === b.edit && a.export === b.export

export async function rightsOn(
  file: Uint8Array,
  { provider, name, key }: FileProtection,
): Promise<UsageRights | Refusal> {
  if (provider.rights === undefined) return everyRight
  try {
    const answer = await provider.rights.of(file.slice(), { name, key, purpose: 'open' })
    return answer === undefined
      ? refuse('not_allowed', 'This key gives no access to the file. Nothing was changed')
      : { edit: answer.edit === true, export: answer.export === true }
  } catch {
    return refuse('unsupported', 'The encryption provider could not read the rights of this file. Nothing was changed')
  }
}
