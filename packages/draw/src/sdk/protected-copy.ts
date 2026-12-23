import { isRefusal, refuse, type Refusal } from '@office/core'
import { lockedCopy, type FileProtection } from './protected-office.ts'
import { rightsOn, sameRights, type UsagePolicy, type UsageRights } from './usage-rights.ts'

export interface OpenedFile {
  readonly protection: FileProtection
  readonly rights: UsageRights
  readonly source: Uint8Array
}
export async function protectedCopy(
  file: Uint8Array,
  protection: FileProtection,
  opened: OpenedFile | undefined,
  policy: UsagePolicy | undefined,
): Promise<Uint8Array | Refusal> {
  const now = opened === undefined ? undefined : await rightsOn(opened.source, opened.protection)
  if (isRefusal(now)) return now
  if (now !== undefined && !now.edit) return refuse('not_allowed', 'You may read this file but not save it')
  const own = opened !== undefined && protection === opened.protection
  if (now !== undefined && !now.export && (policy !== undefined || !own))
    return refuse('not_allowed', 'You may not change who can use this file')
  const { rights } = protection.provider
  if (rights === undefined)
    return policy === undefined
      ? lockedCopy(file, protection)
      : refuse('unsupported', 'This encryption provider cannot apply a usage policy')
  const keeps = own && policy === undefined,
    use = policy !== undefined ? { policy } : keeps ? { keep: opened.source.slice() } : undefined
  if (use === undefined) return lockedCopy(file, protection)
  const locked = await lockedCopy(file, protection, (copy, request) => rights.lock(copy, request, use))
  if (isRefusal(locked)) return locked
  const after = await rightsOn(locked, protection)
  return isRefusal(after) || (keeps && now !== undefined && !sameRights(after, now))
    ? refuse('unsupported', 'The encryption provider did not keep the usage policy. Nothing was saved')
    : locked
}
