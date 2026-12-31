import type { ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { putOnClipboard, beginWith } from '@office/draw/editor/effect'
import type { DocView } from './doc-view.ts'
import { questionShown } from './states/document-editor.ts'

const titles = {
  refused: 'That text could not be saved',
  never: 'That text cannot stand there',
  locked: 'Somebody else is typing here',
  deleted: 'That paragraph is gone',
} as const
export function Questions({ view }: { readonly view: DocView }): ReactNode {
  const asked = usePart(view.followers, 'state', () => questionShown(view.state)),
    canEdit = usePart(view.followers, 'state', () => view.lookShown.canEdit)
  if (asked === undefined) return null
  const { id } = asked,
    leave = (): void => {
      if (asked.kind === 'lost') view.host.forget(String(asked.turn))
      view.drafts.leave(id)
      view.send({ kind: 'answered', id })
    },
    agree = (): void => {
      if (asked.kind !== 'confirm') return
      view.send({ kind: 'answered', id })
      view.drafts.agree(id, asked.edits, asked.says)
    },
    again = (): void => {
      view.send({ kind: 'answered', id })
      view.drafts.again(id)
    }
  const typed = asked.kind === 'notSaved' || asked.kind === 'lost' ? asked.text : '',
    report = (): void => {
      view.say('We could not copy. Choose the words and copy them with the keys')
    },
    copy = (): void => {
      beginWith(putOnClipboard({ text: typed, html: '' }), leave, report)
    }
  const words =
      typed === '' ? null : (
        <>
          <p>
            {asked.kind === 'lost'
              ? 'This is what you had. Copy it if you need it'
              : 'This is what you typed. Copy it if you need it'}
          </p>
          <pre className="ao-kept-text">{typed}</pre>
        </>
      ),
    close = <Press says="Close" look="main" onPress={leave} />,
    buttons =
      typed === '' ? (
        close
      ) : (
        <>
          <Press says="Copy the words" look="plain" onPress={copy} />
          {close}
        </>
      )
  switch (asked.kind) {
    case 'notSaved':
      return (
        <Question
          key={id}
          title={titles[asked.why]}
          onLeave={leave}
          buttons={
            <>
              <Press says="Leave it out" look="plain" onPress={leave} />
              <Press says="Copy the words" look={asked.why === 'never' ? 'main' : 'plain'} onPress={copy} />
              {canEdit && asked.why !== 'never' ? <Press says="Type it again" look="main" onPress={again} /> : null}
            </>
          }
        >
          <p>{asked.message}</p>
          {words}
        </Question>
      )
    case 'lost':
      return (
        <Question key={id} title="A change was not saved" onLeave={leave} buttons={buttons}>
          <p>{asked.message}</p>
          {words ?? <p className="ao-quiet">{`What you did: ${asked.says}`}</p>}
        </Question>
      )
    case 'refused':
      return (
        <Question key={id} title="That cannot be done" onLeave={leave} buttons={close}>
          <p>{asked.message}</p>
        </Question>
      )
    case 'confirm':
      return (
        <Question
          key={id}
          title={asked.title}
          onLeave={leave}
          buttons={
            <>
              <Press says={asked.no} look="plain" onPress={leave} />
              <Press says={asked.yes} look="main" onPress={agree} />
            </>
          }
        >
          <p>{asked.message}</p>
        </Question>
      )
  }
}
