import { frozen } from '@office/core'

type Outcome = 'approved' | 'read' | 'edited' | 'refused' | 'revoked'
interface Entry { readonly operation: string; readonly outcome: Outcome }

export interface AgentControls {
  readonly activity: () => readonly Entry[]
  readonly revokeAll: () => void
  readonly subscribe: (draw: () => void) => () => void
}

export function approvalLog() {
  const history: Entry[] = []
  const listeners = new Set<() => void>()
  const revoke = new Set<() => void>()
  let generation = 0
  const record = (operation: string, outcome: Outcome) => {
    if (history.length === 100) history.shift()
    history.push(frozen({ operation, outcome }))
    for (const draw of listeners) draw()
  }
  const controls: AgentControls = {
    activity: () => frozen([...history]),
    subscribe(draw) {
      listeners.add(draw)
      return () => { listeners.delete(draw) }
    },
    revokeAll() {
      generation++
      const pending = [...revoke]
      revoke.clear()
      for (const stop of pending) stop()
      record('session', 'revoked')
    },
  }
  return {
    controls, record,
    scope() {
      const issued = generation
      return () => issued === generation
    },
    onRevoke(stop: () => void) {
      revoke.add(stop)
      return () => { revoke.delete(stop) }
    },
  }
}

export type ApprovalLog = ReturnType<typeof approvalLog>
