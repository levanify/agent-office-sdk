import { useState, type ReactNode } from 'react'
import { actions, isRefusal, type CellReply } from '@office/core'
import { Entry, Press } from '@office/draw/editor'
import { sourceDimensions } from '../model/table-source.ts'
import type { DeckView } from './deck-view.ts'
import { newTable } from './pasted-cells.ts'

interface Choice {
  readonly view: DeckView
  readonly file: string
}
interface Sample {
  readonly revision: number
  readonly rows: readonly (readonly CellReply[])[]
}
const textOf = (cell: CellReply): string => cell.shown ?? cell.error ?? String(cell.value ?? '')
function Preview({ view, file, range }: Choice & { readonly range: string }): ReactNode {
  const [result, show] = useState<Sample | 'loading' | 'missing'>()
  const size = sourceDimensions(range)
  const allowed = !isRefusal(size) && size.width <= 75
  const read = (): void => {
    if (!allowed) return
    show('loading')
    const report = (): void => {
      show('missing')
    }
    view.host
      .ask('fetch', { id: file, what: 'content', place: range, limit: 500 }, actions.fetch.reply)
      .then(({ revision, cells }) => {
        if (
          cells === undefined ||
          cells.length !== size.height ||
          cells.some(
            (row) =>
              row.length !== size.width ||
              row.some((cell) => !['empty', 'typed', 'calculated', 'saved'].includes(cell.state)),
          )
        ) {
          report()
          return
        }
        show({ revision, rows: cells })
      }, report)
  }
  const sample = typeof result === 'object' ? result : undefined
  const insert = (): void => {
    if (sample === undefined) return
    const edit = newTable(view, view.choice.slide, sample.rows, {
      artifact: file,
      range,
      sourceRevision: sample.revision,
    })
    view.openDialog(undefined)
    view.editNew([edit], 'Insert live sheet')
  }
  return (
    <>
      <div className="ao-row">
        <Press says="Preview live sheet" off={file === '' || !allowed || result === 'loading'} onPress={read} />
        <Press says="Insert live sheet" look="main" off={sample === undefined} onPress={insert} />
      </div>
      {range !== '' && !allowed ? <p role="alert">Choose a sheet range with up to 500 cells and 75 columns.</p> : null}
      {result === 'loading' ? <p role="status">Reading spreadsheet…</p> : null}
      {result === 'missing' ? (
        <p role="alert">Check your access, range and spreadsheet calculation before previewing again.</p>
      ) : null}
      {sample === undefined || !allowed ? null : (
        <>
          <p role="status">
            Revision {sample.revision} · {size.height} × {size.width} cells. Showing up to five rows and five columns.
          </p>
          <table aria-label="Live sheet preview">
            <tbody>
              {sample.rows.slice(0, 5).map((row, y) => (
                <tr key={y}>
                  {row.slice(0, 5).map((cell, x) => (
                    <td key={x}>{textOf(cell)}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
          <p className="ao-quiet">
            This adds a linked table. Open the live sheet from the table to edit the spreadsheet itself.
          </p>
        </>
      )}
    </>
  )
}
export function InsertLiveSheet({ view, file }: Choice): ReactNode {
  const [cells, setCells] = useState('')
  const range = cells.trim()
  return (
    <>
      <Entry says="Live sheet range" value={cells} hint="Sales!A1:D6" onChange={setCells} />
      <Preview key={range} view={view} file={file} range={range} />
    </>
  )
}
