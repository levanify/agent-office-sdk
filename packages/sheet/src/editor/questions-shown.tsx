import type { ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import type { SheetView } from './sheet-view.ts'
import { questionShown } from './states/sheet-editor.ts'

const titles = { refused: 'That could not be put in the cell', locked: 'Somebody else is typing here', deleted: 'This cell is gone' } as const
export function Questions({ view }: { readonly view: SheetView }): ReactNode {
  const asked = usePart(view.followers, 'state', () => questionShown(view.state))
  if (asked === undefined) return null
  const { id } = asked, leave = (): void => { if (asked.kind === 'lost') view.host.forget(String(asked.turn)); view.send({ kind: 'answered', id }); view.keysAfterDialog() }
  const again = (): void => { view.send({ kind: 'typeAgain', id }); view.revealActive(); view.keysAfterDialog() }, agree = (): void => { if (asked.kind !== 'confirm') return; view.send({ kind: 'answered', id }); view.edit(asked.edits, asked.says); view.keysAfterDialog() }
  switch (asked.kind) {
    case 'notSaved': return <Question key={id} title={titles[asked.why]} onLeave={leave} buttons={<><Press says="Leave it out" look="plain" onPress={leave} /><Press says="Type it again" look="main" onPress={again} /></>}><p>{asked.message}</p><pre className="ao-kept-text">{asked.text}</pre></Question>
    case 'lost': return <Question key={id} title="A change was not saved" onLeave={leave} buttons={<Press says="Close" look="main" onPress={leave} />}><p>{asked.message}</p><p className="ao-quiet">{asked.says}</p></Question>
    case 'refused': return <Question key={id} title="That cannot be done" onLeave={leave} buttons={<Press says="Close" look="main" onPress={leave} />}><p>{asked.message}</p></Question>
    case 'confirm': return <Question key={id} title={`${asked.says}?`} onLeave={leave} buttons={<><Press says="Cancel" look="plain" onPress={leave} /><Press says={asked.yes} look="main" onPress={agree} /></>}><p>{asked.message}</p></Question>
  }
}
