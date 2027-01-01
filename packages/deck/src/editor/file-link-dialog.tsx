import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import { Chosen, Entry, Press, Question, setChartData, usePart, useRead } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import { findPlace } from '../model/address.ts'
import type { DeckView } from './deck-view.ts'
import { numberPlaceOf } from './link-target.ts'
import type { Open } from './panel-fields.tsx'
import { InsertLiveSheet } from './insert-live-sheet.tsx'
import { PointLinks } from './point-links.tsx'
import { tableSize } from './chosen-cells.ts'
import { addChart, linkTo, setTableCells } from './raw-edits.ts'

const Found = Schema.Struct({
  results: Schema.Array(Schema.Struct({ id: Schema.String, type: Schema.String, title: Schema.String })),
})
interface FileFound {
  readonly id: string
  readonly title: string
}
const formats = [
  { value: '', says: 'As in the spreadsheet' },
  { value: '#,##0', says: '1,235' },
  { value: '#,##0.0', says: '1,234.6' },
  { value: '0.0%', says: '12.3%' },
  { value: '0.0"x"', says: '12.3x' },
] as const
function search(view: DeckView, query: string): Asked<readonly FileFound[]> {
  return Effect.gen(function* () {
    const { results } = yield* asked(() =>
        view.host.ask('search', { ...(query === '' ? {} : { query }), type: 'spreadsheet' }, Found),
      ),
      titles = new Map(results.filter((r) => r.type === 'spreadsheet').map((r) => [r.id, r.title]))
    return [...titles].map(([id, title]) => ({ id, title }))
  })
}
function link(view: DeckView, file: string, cells: string, format: string, inRows: boolean): void {
  const [shape] = view.choice.shapes,
    spot = shape === undefined ? undefined : view.spot(shape),
    how = { artifact: file, address: cells, ...(format === '' ? {} : { format }) }
  const from = { artifact: file, range: cells, seriesIn: inRows ? 'rows' : 'columns' }
  view.openDialog(undefined)
  if (spot?.kind === 'chart') {
    view.edit([setChartData(view.addressOf(spot.id), from)], 'Take the numbers of a chart from a spreadsheet')
    return
  }
  if (cells.includes(':')) {
    if (
      view.editNew([addChart(view.choice.slide, 'column', from, '')], 'Add a chart from a spreadsheet') &&
      view.panel !== 'chart'
    )
      view.openPanel('chart')
    return
  }
  const place = numberPlaceOf(view)
  if (place !== undefined) view.edit([linkTo(place.at, how, place.part)], 'Link to a spreadsheet')
}
export function FileLinkDialog({ view }: Open): ReactNode {
  const { shapes, slide } = usePart(view.followers, 'state', () => view.look),
    chart = shapes[0]?.kind === 'chart',
    [query, setQuery] = useState(''),
    [found, setFound] = useState<readonly FileFound[]>(),
    [file, setFile] = useState(''),
    [cells, setCells] = useState(''),
    [format, setFormat] = useState<(typeof formats)[number]['value']>(''),
    [series, setSeries] = useState<'columns' | 'rows'>('columns'),
    [said, setSaid] = useState('')
  const find = (): void => {
    setSaid('Looking')
    const report = (): void => {
      setSaid('We could not look for files now. Try again')
    }
    beginWith(
      search(view, query.trim()),
      (list) => {
        setFound(list)
        setFile(list[0]?.id ?? '')
        setSaid(list.length === 0 ? 'No spreadsheet fits' : '')
      },
      report,
    )
  }
  const [layout, setLayout] = useState<'table' | 'scatter' | 'bubble' | 'whole' | 'live'>('table')
  const only = shapes.length === 1 ? shapes[0] : undefined
  const table = only?.kind === 'table' ? only : undefined
  const live = !chart && layout === 'live'
  const whole = table !== undefined && layout === 'whole'
  const size = useRead(view.host, ({ reader }) =>
    table === undefined ? undefined : tableSize(findPlace(reader, slide + '/' + table.id)?.shape?.shown),
  )
  const kind = chart ? view.facts.chart?.kind : layout,
    point = kind === 'scatter' || kind === 'bubble'
  const range = cells.includes(':'),
    place = shapes.length === 1 || range,
    wanted = cells.trim()
  const apply = (): void => {
    if (whole) {
      view.openDialog(undefined)
      view.edit(
        [setTableCells(view.addressOf(table.id), 'all', { source: { artifact: file, range: wanted } })],
        'Link the whole table to a spreadsheet',
      )
      return
    }
    link(view, file, wanted, format, series === 'rows')
  }
  return (
    <Question
      title={chart ? 'Take the numbers from a spreadsheet' : 'Link to a spreadsheet'}
      onLeave={() => {
        view.openDialog(undefined)
      }}
      buttons={
        <>
          <Press
            says="Cancel"
            look="plain"
            onPress={() => {
              view.openDialog(undefined)
            }}
          />
          {point || live ? null : (
            <Press
              says="Link"
              look="main"
              off={file === '' || wanted === '' || !place || (chart && !range)}
              onPress={apply}
            />
          )}
        </>
      }
    >
      <div className="ao-stack">
        <div
          className="ao-row ao-find-file"
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault()
              find()
            }
          }}
        >
          <Entry says="Find a spreadsheet" value={query} hint="Part of its name" onChange={setQuery} />
          <Press says="Find" look="plain" onPress={find} />
        </div>
        {found === undefined || found.length === 0 ? null : (
          <Chosen
            says="Spreadsheet"
            value={file}
            options={found.map((f) => ({ value: f.id, says: f.title }))}
            onChoose={setFile}
          />
        )}
        {said === '' ? null : (
          <p className="ao-quiet" role="status">
            {said}
          </p>
        )}
        {chart ? null : (
          <Chosen
            says="Link as"
            value={layout}
            options={[
              { value: 'table', says: 'Number or column chart' },
              ...(table === undefined ? [] : [{ value: 'whole' as const, says: 'Whole table' }]),
              ...(view.can('addTable') ? [{ value: 'live' as const, says: 'New live sheet' }] : []),
              { value: 'scatter', says: 'Scatter chart' },
              { value: 'bubble', says: 'Bubble chart' },
            ]}
            onChoose={setLayout}
          />
        )}
        {live ? (
          <InsertLiveSheet key={file} file={file} view={view} />
        ) : point ? (
          <PointLinks
            key={kind}
            view={view}
            kind={kind}
            file={file}
            chart={chart && shapes[0] !== undefined ? slide + '/' + shapes[0].id : undefined}
          />
        ) : (
          <>
            {whole && size !== undefined ? (
              <p className="ao-quiet">
                This replaces every cell in the table. Choose a range with {size.rows} rows and {size.columns} columns,
                including the headings.
              </p>
            ) : null}
            <Entry
              says={
                whole
                  ? 'Cells for the whole table'
                  : chart
                    ? 'Cells with the labels and the numbers'
                    : 'Cell for a number, or cells for a chart'
              }
              value={cells}
              hint={whole || chart ? 'Revenue!A1:D6' : 'Revenue!D6'}
              onChange={setCells}
            />
            {whole ? null : range ? (
              <Chosen
                says="Each series is in"
                value={series}
                options={[
                  { value: 'columns', says: 'A column' },
                  { value: 'rows', says: 'A row' },
                ]}
                onChoose={setSeries}
              />
            ) : chart ? null : (
              <Chosen says="How it looks" value={format} options={formats} onChoose={setFormat} />
            )}
            {whole || chart || range ? null : (
              <p className="ao-quiet">
                {shapes.length === 1
                  ? 'The number takes the place of the words you chose, or of all the text in the box or the cell'
                  : 'Choose a text box or a table cell for the number first'}
              </p>
            )}
          </>
        )}
      </div>
    </Question>
  )
}
