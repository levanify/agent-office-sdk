import type { ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import type { DeckView } from './deck-view.ts'
import { questionShown } from './states/deck-editor.ts'

const titles = { refused: 'That text could not be saved', locked: 'Somebody else is typing here', deleted: 'This text box is gone' } as const
export function Questions({ view }: { readonly view: DeckView }): ReactNode {
  const asked = usePart(view.followers, 'state', () => questionShown(view.state))
  if (asked === undefined) return null
  const { id } = asked, leave = (): void => { if (asked.kind === 'lost') view.host.forget(String(asked.turn)); if (asked.kind === 'notSaved') asked.draft?.cancel(); if (asked.kind === 'confirm') asked.typed?.draft.cancel(); view.send({ kind: 'answered', id }); view.keysAfterDialog() }, agree = (): void => { if (asked.kind !== 'confirm') return; view.send({ kind: 'answered', id }); view.edit(asked.edits, asked.says, asked.typed); view.keysAfterDialog() }
  const close = <Press says="Close" look="main" onPress={leave} />
  switch (asked.kind) {
    case 'notSaved': return <Question key={id} title={titles[asked.why]} onLeave={leave} buttons={close}><p>{asked.message}</p>{asked.text === '' ? null : <><p>This is what you typed. Copy it if you need it</p><pre className="ao-kept-text">{asked.text}</pre></>}</Question>
    case 'lost': return <Question key={id} title="A change was not saved" onLeave={leave} buttons={close}><p>{asked.message}</p><p className="ao-quiet">{asked.says}</p></Question>
    case 'refused': return <Question key={id} title="That cannot be done" onLeave={leave} buttons={close}><p>{asked.message}</p></Question>
    case 'confirm': return <Question key={id} title={`${asked.says}?`} onLeave={leave} buttons={<><Press says="Cancel" look="plain" onPress={leave} /><Press says={asked.yes} look="main" onPress={agree} /></>}><p>{asked.message}</p></Question>
  }
}
