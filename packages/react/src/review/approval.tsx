import type { ReactNode } from 'react'
import { Press, Question } from '@office/draw/editor'
import type { ApprovalShown } from '../connection/person-pages.ts'
import { Loads, Nothing, Wrong } from '../controls/loads.tsx'
import { useConnection, useOffice } from '../hooks/use-office.ts'
import { useStore } from '../hooks/use-store.ts'
import { useWork } from '../hooks/use-work.ts'

const ended: Readonly<Record<string, string>> = {
  approved: 'You said yes to this',
  declined: 'You said no to this',
  expired: 'This was not answered within 24 hours, so nothing happened',
  withdrawn: 'This is not needed any more',
}
function Shown({ shown }: { readonly shown: ApprovalShown }): ReactNode {
  return (
    <>
      {shown.app === undefined ? null : (
        <p className="ao-hint">
          Asked by {shown.app}
          {shown.askedBy === undefined ? '' : `, for ${shown.askedBy}`}
        </p>
      )}
      {shown.items.length === 0 ? null : (
        <ul className="ao-asked">
          {shown.items.map((item) => (
            <li key={`${item.name} ${item.detail}`}>
              <b>{item.name}</b>
              <span>{item.detail}</span>
            </li>
          ))}
        </ul>
      )}
    </>
  )
}
const isWaiting = (shown: ApprovalShown): boolean => shown.state === 'waiting'
const titleOf = (all: readonly ApprovalShown[]): string => {
  const says = new Set(all.filter(isWaiting).map((shown) => shown.says)),
    [only] = says
  return only === undefined ? 'This was answered already' : says.size === 1 ? only : `${all.length} things to confirm`
}
export function ApprovalQuestion(): ReactNode {
  const connection = useConnection(),
    [asked] = useStore(connection.toApprove)
  return asked === undefined ? null : (
    <ToAnswer
      key={asked.ids}
      ids={asked.ids}
      onAnswered={(yes, changes) => {
        connection.answered(asked.ids)
        if (yes) asked.after(changes)
        else asked.left()
      }}
    />
  )
}
function ToAnswer({
  ids,
  onAnswered,
}: {
  readonly ids: string
  readonly onAnswered: (yes: boolean, changes?: readonly string[]) => void
}): ReactNode {
  const { approvals, decide } = useConnection(),
    now = useStore(approvals.of(ids)),
    work = useWork()
  const waiting = now.state === 'ready' ? now.value.flatMap((shown) => (isWaiting(shown) ? [shown.id] : [])) : []
  const answer = (yes: boolean): void => {
    work.run(async () => {
      onAnswered(yes, await decide(waiting, yes))
    })
  }
  return (
    <Question
      title={now.state === 'ready' ? titleOf(now.value) : 'One thing to confirm'}
      onLeave={() => {
        onAnswered(false)
      }}
      buttons={
        <>
          <Press
            says="No, leave it"
            look="plain"
            off={work.busy}
            onPress={() => {
              if (waiting.length > 0) answer(false)
              else onAnswered(false)
            }}
          />
          <Press
            says="Yes, go ahead"
            look="main"
            off={work.busy || waiting.length === 0}
            onPress={() => {
              answer(true)
            }}
          />
        </>
      }
    >
      <Loads from={approvals.of(ids)} says="Getting what this is about">
        {(all) =>
          all.map((shown) =>
            isWaiting(shown) ? (
              <Shown key={shown.id} shown={shown} />
            ) : (
              <p key={shown.id}>{ended[shown.state] ?? 'This was answered already'}</p>
            ),
          )
        }
      </Loads>
      <Wrong failure={work.failure} />
    </Question>
  )
}
export function ApprovalScreen({ id }: { readonly id: string }): ReactNode {
  const { approvals, decide } = useConnection(),
    office = useOffice(),
    work = useWork()
  const answer = (yes: boolean): void => {
    work.run(async () => {
      await decide([id], yes)
    })
  }
  return (
    <section className="ao-page" aria-label="Something to approve">
      <Loads from={approvals.of(id)} says="Getting what this is about">
        {(all) =>
          all.map((shown) =>
            isWaiting(shown) ? (
              <div key={shown.id}>
                <h1>{shown.says}</h1>
                <Shown shown={shown} />
                <Wrong failure={work.failure} />
                <div className="ao-page-buttons">
                  <Press
                    says="No, leave it"
                    look="plain"
                    off={work.busy}
                    onPress={() => {
                      answer(false)
                    }}
                  />
                  <Press
                    says="Yes, go ahead"
                    look="main"
                    off={work.busy}
                    onPress={() => {
                      answer(true)
                    }}
                  />
                </div>
                <p className="ao-hint">
                  Nothing happens before you answer. After 24 hours the question goes away by itself.
                </p>
              </div>
            ) : (
              <Nothing key={shown.id} title={ended[shown.state] ?? 'This was answered already'}>
                <p>{shown.says}</p>
                <Press
                  says="Go to my files"
                  look="plain"
                  onPress={() => {
                    office.show({ at: 'files' })
                  }}
                />
              </Nothing>
            ),
          )
        }
      </Loads>
    </section>
  )
}
