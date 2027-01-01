import { useState, type ReactNode } from 'react'
import { atLeast } from '@office/core'
import type { HasMargin } from '@office/draw'
import { Press } from '@office/draw/editor'
import type { WorkHost } from '../connection/file-connection.ts'
import { fromPromise } from '../connection/page-runner.ts'
import { Sure } from '../controls/sure.tsx'
import { useStore } from '../hooks/use-store.ts'

export function SignedNotice({ host }: { readonly host: WorkHost<HasMargin> }): ReactNode {
  const { signed, hasRole, title } = useStore(host),
    [asking, setAsking] = useState(false)
  if (!signed) return null
  return (
    <div className="ao-notices ao-lost" role="status" aria-label="This file is digitally signed">
      <p>
        <b>This file is digitally signed.</b>{' '}
        {atLeast(hasRole, 'editor')
          ? 'You can read it. Any change ends the signature'
          : 'Any change would end the signature, so it can only be read'}
      </p>
      {atLeast(hasRole, 'editor') ? (
        <span className="ao-lost-buttons">
          <Press
            says="Edit anyway"
            onPress={() => {
              setAsking(true)
            }}
          />
        </span>
      ) : null}
      {asking ? (
        <Sure
          title="End the digital signature?"
          go="End it and edit"
          danger
          onYes={fromPromise(() => host.endSignature())}
          onLeave={() => {
            setAsking(false)
          }}
        >
          <p>
            From then on, “{title}” is no longer signed for anybody, and nobody here can bring the signature back. The
            file as it was uploaded can still be downloaded, with its signature.
          </p>
        </Sure>
      ) : null}
    </div>
  )
}
