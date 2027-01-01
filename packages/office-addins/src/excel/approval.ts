import { type Asked } from '../model/host-call.ts'
import type { ApprovalLog } from '../model/activity.ts'
import { taking, readAs, isRefusal, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import { publicationData } from '../model/publication.ts'
import { duringReview, readLease, type HostProvider, type ReadLease } from '../model/read-lease.ts'
import type { Selection } from '../model/selection.ts'

const choices = taking({
  inspect: Schema.Boolean,
  columns: Schema.Array(Schema.Natural).check(Schema.isMaxLength(10000)),
})
type Review = Selection | Exclude<ReturnType<typeof publicationData>, Refusal>
export interface ExcelApproval {
  readonly readChoices: readonly string[]
  readonly approveRead: (
    snapshot: Selection,
    provider: HostProvider,
    grants: typeof choices.Type,
  ) => ReadLease<Review> | Refusal
}

export function excelApproval(
  log: ApprovalLog,
  current: () => Selection | undefined,
  read: (snapshot: Selection) => Asked<Selection | Refusal>,
): ExcelApproval {
  const inspect = 'excel.inspectSelection',
    preview = 'excel.previewPublish'
  return {
    readChoices: [inspect, preview],
    approveRead(snapshot, provider, grants) {
      const reviewed = current()
      if (reviewed === undefined || snapshot !== reviewed)
        return refuse('changed_since', 'Read the selection again before approval.')
      const parsed = readAs(choices, grants)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose a valid read scope.')
      const { columns } = parsed.success,
        operations = new Map<string, (source: Selection) => Review | Refusal>()
      if (parsed.success.inspect) operations.set(inspect, (source) => source)
      if (columns.length > 0) {
        const data = publicationData(snapshot, columns)
        if (isRefusal(data)) return data
        operations.set(preview, (source) => publicationData(source, columns))
      }
      if (operations.size === 0) return refuse('not_allowed', 'Choose at least one operation.')
      return readLease(
        log,
        duringReview(provider, () => current() === snapshot),
        snapshot,
        () => read(snapshot),
        operations,
      )
    },
  }
}
