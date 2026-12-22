import { useState, type ReactNode } from 'react'
import { Press, Question, useRead } from '@office/draw/editor'
import { readContentsCode } from '../model/fields.ts'
import type { DocView } from './doc-view.ts'
import { Chosen, Entry, type Open } from './panel-fields.tsx'
import { insertContents, updateContents, type Beside } from './raw-edits.ts'
import { close, cancel } from './dialog-buttons.tsx'
import { textIn } from './stretch-edits.ts'
const besideHere = (view: DocView): Beside => {
  const { block } = view.over.from
  return textIn(view.doc, block) === '' ? { before: block } : { after: block }
}
const choices = [
  { value: '', says: 'Headings' },
  { value: 'Figure', says: 'Figures' },
  { value: 'Table', says: 'Tables' },
  { value: 'other', says: 'Other caption label' },
] as const
const depths = ['1', '2', '3', '4', '5', '6'] as const
export function ContentsDialog({ view }: Open): ReactNode {
  const [choice, choose] = useState<(typeof choices)[number]['value']>('')
  const [custom, setCustom] = useState('')
  const label = choice === 'other' ? custom.trim() : choice
  const lists = useRead(view.host, ({ reader }) =>
    reader.contentsFields.flatMap((field, index) => {
      const caption = readContentsCode(field.code).caption
      return caption === undefined ? [] : [{ caption, number: index + 1 }]
    }),
  )
  const [title, setTitle] = useState('Contents'),
    [to, setTo] = useState<(typeof depths)[number]>('3'),
    go = (): void => {
      const where = besideHere(view)
      close(view)
      view.edit(
        [insertContents(where, 1, Number(to), title.trim(), choice === '' ? undefined : label)],
        'Add a table of contents',
      )
    }
  return (
    <Question
      title="Add a table of contents"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press
            says="Add"
            look="main"
            off={choice === 'other' && !/^[\p{L}\p{N}][\p{L}\p{N} _-]{0,59}$/u.test(label)}
            onPress={go}
          />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen
          says="List entries"
          value={choice}
          options={choices}
          onChoose={(value) => {
            choose(value)
            setTitle(
              value === ''
                ? 'Contents'
                : value === 'Figure'
                  ? 'List of figures'
                  : value === 'Table'
                    ? 'List of tables'
                    : 'List of captions',
            )
          }}
        />
        {choice === 'other' ? <Entry says="Caption label" value={custom} hint="Exhibit" onChange={setCustom} /> : null}
        <Entry says="Title" value={title} hint="No title" onChange={setTitle} />
        {choice === '' ? (
          <Chosen
            says="Headings down to level"
            value={to}
            options={depths.map((value) => ({ value, says: value }))}
            onChoose={setTo}
          />
        ) : null}
        {lists.map(({ number, caption }) => (
          <Press
            key={number}
            says={'Refresh ' + caption + ' list ' + number}
            look="plain"
            onPress={() => {
              close(view)
              view.edit([updateContents({ contents: 'contents ' + number })], 'Refresh caption list')
            }}
          />
        ))}
      </div>
    </Question>
  )
}
