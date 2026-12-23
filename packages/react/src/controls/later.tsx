import { useState, type ComponentType, type ReactNode } from 'react'
import { oldPage, report } from '../connection/failure.ts'
import { loadPageAgain } from '../hooks/load-page-again.ts'

export type Load<Props> = () => Promise<ComponentType<Props>>
export const later = async <Props extends object>(
  load: Load<Props>,
): Promise<{ readonly default: ComponentType<Props> }> => ({
  default: await load().catch((error: unknown) =>
    report(error, () => (given: Props) => <DidNotArrive load={load} given={given} />),
  ),
})
export function DidNotArrive<Props extends object>({
  load,
  given,
  around,
}: {
  readonly load: Load<Props>
  readonly given: Props
  readonly around?: (says: ReactNode) => ReactNode
}): ReactNode {
  const [Found, setFound] = useState<ComponentType<Props> | undefined>(undefined),
    [trying, setTrying] = useState(false)
  if (Found !== undefined) return <Found {...given} />
  const again = async (): Promise<void> => {
    setTrying(true)
    await load().then(
      (found) => {
        setFound(() => found)
      },
      (error: unknown) => {
        report(error, () => {
          setTrying(false)
        })
      },
    )
  }
  const says = (
    <div className="ao-trouble" role="alert">
      <p>{oldPage().message}</p>
      <button type="button" className="ao-press" data-look="main" disabled={trying} onClick={() => void again()}>
        Try again
      </button>
      <button type="button" className="ao-press" data-look="plain" onClick={loadPageAgain}>
        Load the page again
      </button>
    </div>
  )
  return around === undefined ? says : around(says)
}
