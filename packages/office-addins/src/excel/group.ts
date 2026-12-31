import { Result } from 'effect'
import type { ApprovalLog } from '../model/activity.ts'
import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { access, type HostProvider } from '../model/read-lease.ts'
import { editLease, type EditLease } from '../model/edit-lease.ts'
import {
  roleData,
  transaction,
  verifyReceipt,
  type GroupCommand,
  type GroupReceipt,
  type GroupIntent,
} from '../model/group.ts'
import { settled } from './bindings.ts'
import type { ExcelRuntime } from './excel.ts'

export interface GroupProvider extends HostProvider {
  readonly allows: (intent: GroupIntent) => boolean
  readonly commit: (command: GroupCommand, live: () => boolean) => Promise<unknown>
}
export interface Review {
  readonly preview: GroupCommand
  readonly approve: () => EditLease<GroupReceipt> | Refusal
  readonly revoke: () => void
}
export interface Reporting {
  readonly groupChoices: readonly string[]
  readonly reviewGroup: (provider: GroupProvider, input: unknown) => Promise<Review | Refusal>
}

const denied = () => refuse('not_allowed', 'Approve the source and all destinations in this reporting group.')
const changed = () => refuse('changed_since', 'Wait for automatic calculation and review the current values again.')

async function prepare(
  runtime: ExcelRuntime,
  intent: GroupIntent,
  sourceRevision: number,
): Promise<GroupCommand | Refusal> {
  if (intent.operation === 'excel.revert') {
    const { instance, sheet, chart, binding, revision } = intent.source
    return frozen({ ...intent, sourceRevision, source: { instance, sheet, chart, binding, revision } })
  }
  const source = await runtime.run((context) => settled(context, intent.source))
  if (source === 'stale') return changed()
  if (isRefusal(source)) return source
  const data = roleData(source)
  return isRefusal(data) ? data : frozen({ ...intent, sourceRevision, data })
}

export function reporting(
  log: ApprovalLog,
  runtime: ExcelRuntime,
  supported: boolean,
  writable: () => boolean,
): Reporting {
  return {
    get groupChoices() {
      return supported && writable() ? transaction.members.map((option) => option.fields.operation.literal) : []
    },
    async reviewGroup(provider, input) {
      if (!supported) return refuse('unsupported', 'Publication requires ExcelApi 1.9 and bindings.')
      const parsed = readAs(transaction, input)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Check group destinations, source and expected revision.')
      const intent = frozen(parsed.success)
      const permit = access(log, provider, true)
      if (isRefusal(permit)) return permit
      if (
        permit.tenant !== intent.tenant ||
        permit.instance !== intent.source.instance ||
        permit.selection !== intent.source.binding
      )
        return denied()
      const allowed = () => writable() && permit.live() && provider.allows(intent) === true
      try {
        if (!allowed()) return denied()
        const preview = await prepare(runtime, intent, permit.revision)
        if (!allowed()) return denied()
        if (isRefusal(preview)) return preview
        let grant: EditLease<GroupReceipt> | Refusal | undefined
        const create = () =>
          editLease<GroupReceipt>(
            log,
            provider,
            { ...intent, selection: intent.source.binding },
            permit.instance,
            async (live) => {
              const authorized = () => live() && allowed()
              if (!authorized()) return denied()
              const current = await prepare(runtime, intent, permit.revision)
              if (!authorized()) return denied()
              if (isRefusal(current)) return current
              if (JSON.stringify(current) !== JSON.stringify(preview)) return changed()
              const result = await provider.commit(preview, authorized)
              return authorized() ? verifyReceipt(intent, result) : denied()
            },
          )
        const revoke = () => {
          permit.revoke()
          if (grant && !isRefusal(grant)) grant.revoke()
        }
        return {
          preview,
          revoke,
          approve() {
            try {
              if (!allowed()) {
                revoke()
                return denied()
              }
              grant ??= create()
              return grant
            } catch {
              revoke()
              return refuse('host_unavailable', 'Check access and review the group again.')
            }
          },
        }
      } catch {
        return refuse('host_unavailable', 'Reconnect the workbook and review this group again.')
      }
    },
  }
}
