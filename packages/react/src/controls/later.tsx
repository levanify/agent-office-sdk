import { asked, beginWith } from '@office/draw/editor/effect'
import { useState, type ComponentType, type ReactNode } from 'react'
import { oldPage, report } from '../connection/failure.ts'
import { loadPageAgain } from '../hooks/load-page-again.ts'

export type Load<Props> = () => Promise<ComponentType<Props>>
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
  const again = (): void => {
    setTrying(true)
    beginWith(
      asked(load),
      (found) => {
        setFound(() => found)
      },
      ({ cause }) => {
        report(cause, () => {
          setTrying(false)
        })
      },
    )
  }
  const says = (
    <div className="ao-trouble" role="alert">
      <p>{oldPage().message}</p>
      <button type="button" className="ao-press" data-look="main" disabled={trying} onClick={again}>
        Try again
      </button>
      <button type="button" className="ao-press" data-look="plain" onClick={loadPageAgain}>
        Load the page again
      </button>
    </div>
  )
  return around === undefined ? says : around(says)
}
