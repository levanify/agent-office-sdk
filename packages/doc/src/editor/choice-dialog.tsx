import { useState, type ReactNode } from 'react'
import { Press, Question, usePart } from '@office/draw/editor'
import { readBlockId } from '../model/ids.ts'
import { choiceOf, validChoices, type Option } from '../model/word-choices.ts'
import { Chosen, Entry, Tick, type Open } from './panel-fields.tsx'
import { control } from './raw-edits.ts'

function selection(view: Open['view']) {
  const at = view.over.to.block,
    id = readBlockId(at),
    p = id === undefined ? undefined : view.doc.find(id)
  return { at, version: view.doc.version, current: p === undefined ? undefined : choiceOf(p) }
}
export function ChoiceDialog({ view, close }: Open & { readonly close: () => void }): ReactNode {
  const [{ at, version, current }] = useState(() => selection(view))
  const [options, write] = useState<readonly Option[]>(
    () =>
      current?.options ?? [
        { value: 'new', label: 'New' },
        { value: 'done', label: 'Done' },
      ],
  )
  const [selected, select] = useState(() =>
    Math.max(
      0,
      options.findIndex((item) => item.value === current?.selected),
    ),
  )
  const [status, setStatus] = useState(current?.status ?? false)
  const changed = usePart(
    view.followers,
    'state',
    () => view.doc.version !== version || !view.canEdit || !view.can('control'),
  )
  const valid = validChoices(options)
  const update = (at: number, next: Option) => write(options.map((item, i) => (i === at ? next : item)))
  const remove = (at: number) => {
    write(options.filter((_, i) => i !== at))
    select(selected === at ? 0 : selected > at ? selected - 1 : selected)
  }
  const apply = (plain: boolean): void => {
    if (changed || version !== view.doc.version || !view.canEdit || !view.can('control')) return
    const item = options[selected]
    if (!item || (!plain && !valid)) return
    const edit = plain ? control(at, null) : control(at, item.value, options, status)
    if (view.edit([edit], plain ? 'Keep text only' : 'Save choice')) close()
  }
  return (
    <Question
      title="Choice or status"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          {current === undefined ? null : (
            <Press says="Keep text only" look="plain" off={changed} onPress={() => apply(true)} />
          )}
          <Press says="Save choice" look="main" off={changed || !valid} onPress={() => apply(false)} />
        </>
      }
    >
      <div className="ao-stack">
        <Tick says="Status list" on={status} onTurn={setStatus} />
        <Chosen
          says="Selected value"
          value={String(selected)}
          options={options.map((item, i) => ({
            value: String(i),
            says: item.label !== '' ? item.label : 'Option ' + (i + 1),
          }))}
          onChoose={(v) => select(Number(v))}
        />
        <p className="ao-quiet">Readers see the selected label. Keep values stable when renaming labels.</p>
        {changed ? (
          <p role="alert">The document changed. Reopen the choices to edit this paragraph.</p>
        ) : valid ? null : (
          <p role="alert">
            Give every choice a different value and label. Use up to 40 letters or digits for values and 80 characters
            for labels.
          </p>
        )}
        {options.map((item, i) => (
          <div className="ao-bar-part" key={i}>
            <Entry says={'Value ' + (i + 1)} value={item.value} onChange={(value) => update(i, { ...item, value })} />
            <Entry says={'Label ' + (i + 1)} value={item.label} onChange={(label) => update(i, { ...item, label })} />
            {options.length > 2 ? (
              <Press says={'Remove option ' + (i + 1)} look="plain" onPress={() => remove(i)} />
            ) : null}
          </div>
        ))}
        <Press
          says="Add option"
          look="plain"
          off={options.length >= 32}
          onPress={() => write([...options, { value: '', label: '' }])}
        />
      </div>
    </Question>
  )
}
