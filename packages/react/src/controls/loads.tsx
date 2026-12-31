import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import type { Failure } from '../connection/failure.ts'
import type { Resource } from '../connection/resource.ts'
import { useStore } from '../hooks/use-store.ts'
import { begin } from '../connection/page-runner.ts'

export function Trouble({
  failure,
  onAgain,
}: {
  readonly failure: Failure
  readonly onAgain?: (() => void) | undefined
}): ReactNode {
  return (
    <div className="ao-trouble" role="alert">
      <p>{failure.message}</p>
      {onAgain === undefined ? null : <Press says="Try again" look="plain" onPress={onAgain} />}
    </div>
  )
}
export function Wrong({ failure }: { readonly failure: Failure | undefined }): ReactNode {
  return failure === undefined ? null : (
    <p className="ao-wrong" role="alert">
      {failure.message}
    </p>
  )
}
export function Waiting({ says, lines }: { readonly says: string; readonly lines?: number | undefined }): ReactNode {
  return (
    <div className="ao-waiting" role="status" aria-label={says}>
      {Array.from({ length: lines ?? 4 }, (_, line) => (
        <i key={`line ${line}`} />
      ))}
    </div>
  )
}
export function Nothing({ title, children }: { readonly title: string; readonly children?: ReactNode }): ReactNode {
  return (
    <div className="ao-nothing">
      <h2>{title}</h2>
      {children}
    </div>
  )
}
export function Loads<T>({
  from,
  says,
  lines,
  children,
}: {
  readonly from: Pick<Resource<T>, 'view' | 'subscribe' | 'refresh'>
  readonly says: string
  readonly lines?: number
  readonly children: (value: T) => ReactNode
}): ReactNode {
  const now = useStore(from)
  switch (now.state) {
    case 'loading':
      return <Waiting says={says} lines={lines} />
    case 'failed':
      return (
        <Trouble
          failure={now.failure}
          onAgain={() => {
            begin(from.refresh)
          }}
        />
      )
    case 'ready':
      return children(now.value)
  }
}
