import type { ReactNode } from 'react'
import { Icon } from '@office/draw/editor'
import { Wrong } from '../controls/loads.tsx'
import { hereAfterSignIn, originOf } from '../hooks/page.ts'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useWork } from '../hooks/use-work.ts'
import type { SignInProps } from './workspace.tsx'

export function SignIn({ again, why, places }: SignInProps): ReactNode {
  const { session } = useConnection(),
    { settings } = useOffice(),
    work = useWork(),
    server = originOf(settings.server),
    isIn = places.length > 0
  return (
    <div className="ao-sign-in">
      <p className="ao-brand">
        <Icon name="sheet" />
        Agent Office
      </p>
      <h1>
        {why !== undefined
          ? 'You cannot go in now'
          : isIn
            ? 'Where do you want to work?'
            : again
              ? 'Sign in again'
              : 'Sign in'}
      </h1>
      {why !== undefined ? (
        <p className="ao-hint">{why}.</p>
      ) : again && !isIn ? (
        <p className="ao-hint">Your session has ended. What you typed is kept here, and is saved after you sign in.</p>
      ) : null}
      <Wrong failure={work.failure} />
      {isIn ? (
        <div className="ao-choosing">
          {places.map(({ id, name }) => (
            <button
              key={id}
              type="button"
              className="ao-item"
              disabled={work.busy}
              onClick={() => {
                work.run(() => session.workIn(id))
              }}
            >
              {name}
            </button>
          ))}
        </div>
      ) : (
        <a
          className="ao-press"
          data-look="main"
          href={`${server}/access/signin?${new URLSearchParams({ return: hereAfterSignIn() }).toString()}`}
          target={again ? '_blank' : undefined}
          rel={again ? 'noopener' : undefined}
        >
          Sign in
        </a>
      )}
      {why === undefined ? null : (
        <a className="ao-press" data-look="plain" href={`${server}/organisation/back`}>
          Bring it back
        </a>
      )}
    </div>
  )
}
