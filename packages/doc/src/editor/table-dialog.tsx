import { useState, type ReactNode } from 'react'
import type { EditCommand } from '@office/core'
import { Press, Question, usePart } from '@office/draw/editor'
import type { addTable as addTableEdit } from '../edits/tables/add-table.ts'
import type { Conversion } from '../model/table-conversion.ts'
import { LiveSheetChoice } from './linked-table.tsx'
import { Chosen, Entry, Part, type Open } from './panel-fields.tsx'
import { addTable } from './raw-edits.ts'
import { textIn } from './stretch-edits.ts'
const whole = (text: string, most: number): number | undefined => {
  const n = Number(text)
  return Number.isInteger(n) && n >= 1 && n <= most ? n : undefined
}
export function TableDialog({ view }: Open): ReactNode {
  const [rows, setRows] = useState('3'),
    [columns, setColumns] = useState('4'),
    high = whole(rows, 500),
    wide = whole(columns, 40)
  const close = () => view.openDialog(undefined)
  const [delimiter, setDelimiter] = useState<Conversion['delimiter']>('tab')
  const table = usePart(view.followers, 'state', () => view.lookShown.table?.table)
  const title = table === undefined ? 'Convert text to table' : 'Convert table to text'
  const convert = (): void => {
    const { from, to } = view.over
    const start = view.doc.blocks.findIndex((b) => b.id === (table ?? from.block))
    const request: EditCommand<typeof addTableEdit> = {
      edit: 'addTable',
      convert:
        table === undefined
          ? { direction: 'toTable', from: from.block, through: to.block, delimiter }
          : { direction: 'toText', table, delimiter },
    }
    close()
    if (!view.edit([request], title)) return
    const destination = view.doc.blocks
      .slice(start)
      .find((b) => b.kind === (table === undefined ? 'table' : 'paragraph'))
    if (destination !== undefined) view.goToPlace(destination.id)
  }
  const go = (): void => {
    if (high === undefined || wide === undefined) return
    const { block } = view.over.from,
      empty = textIn(view.doc, block) === ''
    close()
    view.edit(
      [
        addTable(
          empty ? { before: block } : { after: block },
          Array.from({ length: high }, () => Array.from({ length: wide }, () => '')),
        ),
      ],
      'Add a table',
      empty ? { block, by: -high * wide, at: 0 } : { block, by: 1, at: 0 },
    )
  }
  return (
    <Question
      title="Add a table"
      onLeave={close}
      buttons={
        <>
          <Press says="Cancel" look="plain" onPress={close} />
          <Press says="Add" look="main" off={high === undefined || wide === undefined} onPress={go} />
        </>
      }
    >
      <div className="ao-pair">
        <Entry says="Rows" value={rows} onChange={setRows} />
        <Entry says="Columns" value={columns} onChange={setColumns} />
      </div>
      {table === undefined && view.can('addTable') ? (
        <Part title="Live spreadsheet">
          <LiveSheetChoice view={view} />
        </Part>
      ) : null}
      <Part title="Convert selection">
        <p className="ao-quiet">
          {table === undefined
            ? 'Replace the selected paragraphs with a table. Quoted fields can contain line breaks and separators.'
            : 'Replace the whole table with plain text. Quoted fields preserve line breaks and separators.'}{' '}
          Formatting is removed.
        </p>
        <Chosen
          says="Delimiter"
          value={delimiter}
          onChoose={setDelimiter}
          options={[
            { value: 'tab', says: 'Tab' },
            { value: 'comma', says: 'Comma' },
            { value: 'semicolon', says: 'Semicolon' },
            { value: 'pipe', says: 'Vertical bar' },
          ]}
        />
        <Press says={title} look="plain" onPress={convert} />
      </Part>
    </Question>
  )
}
