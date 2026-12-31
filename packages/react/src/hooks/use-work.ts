import { Effect } from 'effect'
import { begin } from '@office/draw/editor/effect'
import { useState } from 'react'
import type { Failure } from '../connection/failure.ts'
import { settled, type Work } from '../connection/page-runner.ts'

interface Working {
  readonly busy: boolean
  readonly failure: Failure | undefined
  readonly run: (work: Work) => void
  readonly clear: () => void
}
export function useWork(): Working {
  const [busy, setBusy] = useState(false),
    [failure, setFailure] = useState<Failure | undefined>(undefined)
  const run = (work: Work): void => {
    if (busy) return
    setBusy(true)
    setFailure(undefined)
    begin(
      Effect.map(Effect.result(settled(work)), (end) => {
        if (end._tag === 'Failure') setFailure(end.failure)
        setBusy(false)
      }),
    )
  }
  return {
    busy,
    failure,
    run,
    clear: () => {
      setFailure(undefined)
    },
  }
}
