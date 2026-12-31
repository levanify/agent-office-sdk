import { Result } from 'effect'
import type { ApprovalLog } from '../model/activity.ts'
import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { approvedReads, type HostProvider } from '../model/read-lease.ts'
import { definition, type Mapped } from '../model/source.ts'
import { connected, type Connected } from './events.ts'
import { settled } from './bindings.ts'
import type { ExcelRuntime } from './excel.ts'

export interface Comparison {
  readonly mode: 'manual' | 'automatic'
  readonly state: 'initial' | 'changed' | 'unchanged' | 'stale'
  readonly sequence: number
  readonly affected: readonly string[]
}

export interface Reconciliation {
  readonly canReconcile: boolean
  readonly approveReconcile: (provider: HostProvider, source: unknown) => Connected | Refusal
}

function roles({ snapshot, keyColumn, valueColumns }: Mapped) {
  const columns = [keyColumn, ...valueColumns]
  return JSON.stringify({
    columns: columns.map((column) => snapshot.hiddenColumns[column]),
    hidden: snapshot.hiddenRows,
    rows: snapshot.rows.map((row) => columns.map((column) => row[column])),
  })
}

export function reconciliation(log: ApprovalLog, runtime: ExcelRuntime, supported: boolean): Reconciliation {
  return {
    canReconcile: supported,
    approveReconcile(provider, source) {
      if (!supported) return refuse('unsupported', 'Calculation checks require ExcelApi 1.9.')
      const parsed = readAs(definition, source)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Review the saved source.')
      const saved = parsed.success
      let previous: string | undefined
      let sequence = 0
      let pending: Promise<Comparison | Refusal> | undefined
      const compare = async (): Promise<Comparison | Refusal> => {
        const current = await runtime.run((context) => settled(context, saved))
        if (current === 'stale') return frozen({ mode: 'manual', state: 'stale', sequence, affected: [] })
        if (isRefusal(current)) return current
        const next = roles(current)
        if (previous === next) return frozen({ mode: 'manual', state: 'unchanged', sequence, affected: [] })
        const state = previous === undefined ? 'initial' : 'changed'
        sequence++
        previous = next
        return frozen({ mode: 'manual', state, sequence, affected: [saved.chart] })
      }
      const read = () => {
        pending ??= compare().finally(() => {
          pending = undefined
        })
        return pending
      }
      const lease = approvedReads(log, provider, new Map([['excel.reconcile', read]]), saved.instance)
      return isRefusal(lease) ? lease : connected(log, runtime, saved, lease)
    },
  }
}
