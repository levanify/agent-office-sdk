import type { EditCommand } from '@office/core'
import { Press, usePart, useRead } from '@office/draw/editor'
import type { ReactNode } from 'react'
import type { setList } from '../edits/blocks/set-list.ts'
import { taskOf } from '../model/list-task.ts'
import { Part, Tick, type Open } from './panel-fields.tsx'

export function ListTasks({ view }: Open): ReactNode {
  const here = usePart(view.followers, 'state', () =>
    view.over.from.block === view.over.to.block ? view.over.from.block : undefined,
  )
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  const tasks = useRead(view.host, ({ reader }) =>
    reader.blocks.flatMap(({ kind, id, element }) => {
      if (kind !== 'paragraph' || reader.storyOf(id)?.pathTo(id).length !== 1) return []
      const label = reader.label(id)
      if (label === undefined) return []
      const task = taskOf(element, reader.inline(element).text)
      return [
        {
          id,
          checked: task?.checked,
          name: label.text + ' ' + (task?.label === '' ? 'Untitled task' : (task?.label ?? '')),
        },
      ]
    }),
  )
  const list = tasks.filter((t) => t.checked !== undefined)
  const current = tasks.find((t) => t.id === here && t.checked === undefined)
  if (list.length === 0 && current === undefined) return null
  const change = (id: string, checked: boolean, says: string): void => {
    const request: EditCommand<typeof setList> = { edit: 'setList', paragraphs: [id], checked }
    view.edit([request], says)
  }
  return (
    <Part title="Tasks">
      {canEdit && current !== undefined ? (
        <Press says="Make a task" look="plain" onPress={() => change(current.id, false, 'Make a task')} />
      ) : null}
      {list.map(({ id, name, checked }) => (
        <Tick
          key={id}
          says={name}
          on={checked === true}
          off={!canEdit}
          onTurn={(on) => change(id, on, on ? 'Complete task' : 'Reopen task')}
        />
      ))}
    </Part>
  )
}
