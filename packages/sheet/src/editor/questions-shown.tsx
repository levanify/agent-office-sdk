import type { ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { MergeDialog } from './merge-dialog.tsx'
import { copyText } from './copying.ts'
import { ReportDialog } from './report-dialog.tsx'
import type { SheetView } from './sheet-view.ts'
import { questionShown } from './states/sheet-editor.ts'

const titles = {
  refused: 'That could not be put in the cell',
  changed: 'Somebody else changed this meanwhile',
  locked: 'Somebody else is typing here',
  deleted: 'This cell is gone',
} as const
export function Questions({ view }: { readonly view: SheetView }): ReactNode {
  const asked = usePart(view.followers, 'state', () => questionShown(view.state)),
    canEdit = usePart(view.followers, 'state', () => view.canEdit)
  if (asked === undefined) return null
  const { id } = asked
  const leave = (): void => {
    if (asked.kind === 'notSaved' || asked.kind === 'doubt') {
      view.typing.leave(asked)
      return
    }
    if (asked.kind === 'lost') view.host.forget(String(asked.turn))
    view.send({ kind: 'answered', id })
  }
  switch (asked.kind) {
    case 'notSaved': {
      const on =
        asked.why === 'deleted' || !canEdit ? (
          <Press
            says="Copy the text"
            look="main"
            onPress={() => {
              copyText(view, asked.text, leave)
            }}
          />
        ) : (
          <Press
            says="Type it again"
            look="main"
            onPress={() => {
              view.typing.again(asked)
              view.revealActive()
            }}
          />
        )
      return (
        <Question
          key={id}
          title={titles[asked.why]}
          onLeave={leave}
          buttons={
            <>
              <Press says="Leave it out" look="plain" onPress={leave} />
              {on}
            </>
          }
        >
          <p>{asked.message}</p>
          <pre className="ao-kept-text">{asked.text}</pre>
        </Question>
      )
    }
    case 'doubt':
      return (
        <Question
          key={id}
          title={`${asked.says}?`}
          onLeave={leave}
          buttons={
            <>
              <Press says="Cancel" look="plain" onPress={leave} />
              <Press
                says="Keep it"
                look="main"
                onPress={() => {
                  view.typing.keep(asked)
                }}
              />
            </>
          }
        >
          <p>{asked.message}</p>
        </Question>
      )
    case 'lost':
      return (
        <Question
          key={id}
          title="A change was not saved"
          onLeave={leave}
          buttons={<Press says="Close" look="main" onPress={leave} />}
        >
          <p>{asked.message}</p>
          <p className="ao-quiet">{asked.says}</p>
        </Question>
      )
    case 'refused':
      return (
        <Question
          key={id}
          title="That cannot be done"
          onLeave={leave}
          buttons={<Press says="Close" look="main" onPress={leave} />}
        >
          <p>{asked.message}</p>
        </Question>
      )
    case 'merge':
      return <MergeDialog key={id} view={view} message={asked.message} leave={leave} />
    case 'report':
      return <ReportDialog key={id} view={view} message={asked.message} leave={leave} />
    case 'confirm':
      return (
        <Question
          key={id}
          title={`${asked.says}?`}
          onLeave={leave}
          buttons={
            <>
              <Press says="Cancel" look="plain" onPress={leave} />
              <Press
                says={asked.yes}
                look="main"
                onPress={() => {
                  view.agree(asked)
                }}
              />
            </>
          }
        >
          <p>{asked.message}</p>
        </Question>
      )
  }
}
