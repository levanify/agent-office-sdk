import { useState, type ReactNode } from 'react'
import { Chosen, Press, Question, Tick, useRead } from '@office/draw/editor'
import { effectOf, mergeChanges } from '../model/merge-content.ts'
import { addressesOf } from './command-edits.ts'
import { mergeCells } from './raw-edits.ts'
import { shownText } from './read-aloud.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick } from './states/choosing.ts'

type Method = 'merge' | 'across'
export function MergeDialog({
  view,
  message,
  leave,
}: {
  readonly view: SheetView
  readonly message: string
  readonly leave: () => void
}): ReactNode {
  const [opened] = useState(() => {
    function preview(how: Method) {
      const changes: { readonly action: string; readonly content: string }[] = []
      let count = 0
      for (const pick of view.state.choice.picks) {
        const displaced = mergeChanges(view.sheet, boxOfPick(pick), how)
        count += displaced.length
        for (const entry of displaced.slice(0, 10 - changes.length)) {
          const { row, column } = entry.at
          const content = shownText(view, row, column)
          changes.push({
            action: effectOf(entry),
            content:
              content.length > 120 ? content.slice(0, 120) + '…' : content === '' ? 'No displayed value' : content,
          })
        }
      }
      return { changes, count }
    }

    return { begun: view.begun, ranges: addressesOf(view), merge: preview('merge'), across: preview('across') }
  })
  const [how, setHow] = useState<Method>('merge')
  const [accepted, accept] = useState(false)
  const { changes, count } = opened[how]
  const { stale, canEdit } = useRead(view.host, ({ revision }) => ({
    stale: revision !== opened.begun.since,
    canEdit: view.canEdit,
  }))
  const off = stale || !canEdit || (count > 0 && !accepted)
  const apply = (): void => {
    if (off || view.begun.since !== opened.begun.since) return
    leave()
    view.edit(
      opened.ranges.map((range) => mergeCells(range, how, accepted)),
      'Merge cells',
      opened.begun,
    )
  }
  return (
    <Question
      title="Merge cells"
      onLeave={leave}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={leave} />
          <Press says="Merge" look="main" off={off} onPress={apply} />
        </>
      }
    >
      {stale ? (
        <p role="alert">The workbook changed. Cancel and review the cells again.</p>
      ) : (
        <>
          <p>{message}</p>
          <Chosen
            says="Merge method"
            value={how}
            options={[
              { value: 'merge', says: 'One cell per selection' },
              { value: 'across', says: 'Merge across each row' },
            ]}
            onChoose={(method) => {
              setHow(method)
              accept(false)
            }}
          />
          {count === 0 ? (
            <p>No values will move or be removed.</p>
          ) : (
            <>
              <p>
                {count} {count === 1 ? 'cell will change.' : 'cells will change.'}
                {count > changes.length ? ' Showing the first 10.' : ''}
              </p>
              <table>
                <thead>
                  <tr>
                    <th>Change</th>
                    <th>Current value</th>
                  </tr>
                </thead>
                <tbody>
                  {changes.map(({ action, content }, i) => (
                    <tr key={i}>
                      <td>{action}</td>
                      <td>{content}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <Tick says="Allow these moves and removals" on={accepted} onTurn={accept} />
            </>
          )}
        </>
      )}
    </Question>
  )
}
