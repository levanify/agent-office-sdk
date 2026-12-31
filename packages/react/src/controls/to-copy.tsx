import { Effect } from 'effect'
import type { ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import { copyText } from '../hooks/page.ts'
import { useConnection } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import { fromPromise } from '../connection/page-runner.ts'

interface Copied {
  readonly says: string
  readonly text: string
}
export function ToCopy({ says, text }: Copied): ReactNode {
  const { say } = useConnection(),
    work = useWork()
  return (
    <div className="ao-to-copy">
      <code>{text}</code>
      <Press
        says="Copy"
        icon="duplicate"
        look="plain"
        onPress={() => {
          work.run(
            Effect.map(
              fromPromise(() => copyText(text)),
              () => {
                say(`Copied ${says}`)
              },
            ),
          )
        }}
      />
    </div>
  )
}
