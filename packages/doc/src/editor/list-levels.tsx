import { Press, usePart, useRead } from '@office/draw/editor'
import { useState, type ReactNode } from 'react'
import { readBlockId } from '../model/ids.ts'
import { Part, Chosen, Entry, type Open, type Pick } from './panel-fields.tsx'
import { setList } from './raw-edits.ts'

function Restart({ view, at, current }: Open & { readonly at: string; readonly current: number }): ReactNode {
  const [text, setText] = useState(String(current))
  const restartAt = Number(text)
  const valid = /^\d+$/.test(text) && Number.isInteger(restartAt) && restartAt <= 32767
  return (
    <>
      <Entry says="Restart at" value={text} onChange={setText} />
      {!valid ? <p role="alert">Enter a whole number from 0 to 32,767.</p> : null}
      <Press
        says="Restart numbering"
        look="plain"
        off={!valid}
        onPress={() => {
          view.edit([setList([at], { restartAt })], 'Restart numbering')
        }}
      />
    </>
  )
}
const levels: readonly Pick<string>[] = Array.from({ length: 9 }, (_, i) => ({
  value: String(i + 1),
  says: String(i + 1),
}))
export function ListLevels({ view }: Open): ReactNode {
  const at = usePart(view.followers, 'state', () => (view.canEdit ? view.over.from.block : undefined))
  const { current, anchors } = useRead(view.host, ({ reader }) => {
    const id = readBlockId(at),
      index = id === undefined ? undefined : reader.blockAt(id)
    if (id === undefined || index === undefined || reader.blocks[index]?.kind !== 'paragraph')
      return { current: undefined, anchors: [] }
    const here = reader.label(id)
    const current =
      here === undefined
        ? undefined
        : { depth: here.depth + 1, number: here.level.format === 'bullet' ? undefined : here.number }
    const anchors = reader.blocks.slice(0, index).flatMap((block) => {
      if (block.kind !== 'paragraph') return []
      const marker = reader.label(block.id)
      if (marker === undefined || marker.level.format === 'bullet' || marker.text === '') return []
      const name = reader.inline(block.element).text.trim().slice(0, 80)
      return [{ value: String(block.id), says: marker.text + ' ' + name }]
    })
    return { current, anchors }
  })
  if (at === undefined || (current === undefined && anchors.length === 0)) return null
  return (
    <Part title="List">
      {current !== undefined ? (
        <Chosen
          says="List level"
          value={String(current.depth)}
          options={levels}
          onChoose={(level) => {
            view.edit([setList(view.chosenParagraphs, { level: Number(level) })], 'Change list level')
          }}
        />
      ) : null}
      {anchors.length === 0 ? null : (
        <Chosen
          says="Continue from"
          value=""
          options={[{ value: '', says: 'Choose an earlier item' }, ...anchors]}
          onChoose={(continues) => {
            if (continues !== '') view.edit([setList(view.chosenParagraphs, { continues })], 'Continue numbering')
          }}
        />
      )}
      {current?.number === undefined ? null : (
        <Restart key={at + '-' + current.number} view={view} at={at} current={current.number} />
      )}
    </Part>
  )
}
