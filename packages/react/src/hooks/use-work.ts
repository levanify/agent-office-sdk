import { useState } from 'react'
import { report, type Failure } from '../connection/failure.ts'

export interface Work {
  readonly busy: boolean
  readonly failure: Failure | undefined
  readonly run: (go: () => Promise<void>) => void
  readonly clear: () => void
}
export function useWork(): Work {
  const [busy, setBusy] = useState(false), [failure, setFailure] = useState<Failure | undefined>(undefined)
  const run = (go: () => Promise<void>): void => {
    if (busy) return
    setBusy(true)
    setFailure(undefined)
    go().catch((error: unknown) => { report(error, setFailure) }).finally(() => { setBusy(false) })
  }
  return { busy, failure, run, clear: () => { setFailure(undefined) } }
}
