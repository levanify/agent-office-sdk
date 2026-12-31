import type { ReactNode } from 'react'
import { NumberFormats } from '@office/draw'
import { Icon, IconPress, isOffline, Menu, OfflineWord, usePart, usePartOfFile } from '@office/draw/editor'
import { asked, beginWith } from '@office/draw/editor/effect'
import { reachOf } from './reach.ts'
import type { SheetView } from './sheet-view.ts'
import { fieldOf } from './states/sheet-editor.ts'

interface Open {
  readonly view: SheetView
}
const many = (count: number, one: string, more: string): string =>
  `${new Intl.NumberFormat('en').format(count)} ${count === 1 ? one : more}`
function Calculation({ view }: Open): ReactNode {
  const unsure = usePart(view.followers, 'waiting', () => view.waiting.formulas.unsure),
    waits = usePart(view.followers, 'waiting', () => view.waiting.count),
    offline = usePartOfFile(view.host, isOffline),
    sending = usePartOfFile(view.host, (v) => v.waiting),
    unfinished = usePartOfFile(view.host, (v) => v.unfinished)
  if (offline) return <OfflineWord waiting={sending} />
  if (waits > 0) return <span className="ao-status-word">Calculating {many(waits, 'result', 'results')}</span>
  if (unsure > 0)
    return (
      <button
        type="button"
        className="ao-status-word"
        data-kind="warn"
        title="Show these formulas"
        onClick={() => {
          view.openPanel('checks')
        }}
      >
        <Icon name="warning" />
        {many(unsure, 'result is', 'results are')} not up to date
      </button>
    )
  return <span className="ao-status-word">{sending > 0 ? 'Saving' : unfinished > 0 ? 'Not saved yet' : 'Ready'}</span>
}
function Mode({ view }: Open): ReactNode {
  const notice = usePart(view.followers, 'state', () => view.notice),
    way = usePart(view.followers, 'state', () => fieldOf(view.state)?.way)
  if (notice !== undefined)
    return (
      <span className="ao-status-word ao-notice" role="status">
        {notice}
      </span>
    )
  return way === undefined ? (
    <Calculation view={view} />
  ) : (
    <span className="ao-status-word">
      {way === 'quick' ? 'Typing. The arrow keys move to another cell' : 'Typing. The arrow keys move in the text'}
    </span>
  )
}
function Reach({ view }: Open): ReactNode {
  const old = usePart(view.followers, 'state', () => view.links.all.filter((l) => l.state === 'changed').length)
  const lastRow = usePart(view.followers, 'state', () => reachOf(view)?.lastRow),
    fromRight = usePart(view.followers, 'state', () => view.sheet.parts.view.fromRight)
  return (
    <>
      {old === 0 ? null : (
        <button
          type="button"
          className="ao-status-word ao-status-more"
          data-kind="warn"
          title="Show them"
          onClick={() => {
            if (view.panel !== 'files') view.openPanel('files')
          }}
        >
          <Icon name="warning" />
          {old === 1 ? 'One linked number has changed' : `${old} linked numbers have changed`}
        </button>
      )}
      {fromRight ? (
        <span
          className="ao-status-word ao-status-more"
          data-kind="warn"
          title="In Excel column A of this sheet is on the right. Nothing in the file is changed"
        >
          <Icon name="warning" />
          Right-to-left sheet, shown from left to right
        </span>
      ) : null}
      {lastRow === undefined ? null : (
        <button
          type="button"
          className="ao-status-word ao-status-more"
          data-kind="warn"
          title="The sheet is too tall for the browser at this zoom"
          onClick={() => {
            const { zoom } = reachOf(view) ?? view
            view.setZoom(zoom)
            view.revealInNextFrame()
          }}
        >
          <Icon name="warning" />
          Rows below {new Intl.NumberFormat('en').format(lastRow)} need a smaller zoom
        </button>
      )}
    </>
  )
}
function Sums({ view }: Open): ReactNode {
  const totals = usePart(view.followers, 'totals', () => view.totals.now),
    date1904 = usePartOfFile(view.host, (file) => file.reader.calculation.date1904)
  if (totals === undefined) return null
  const formats = new NumberFormats({ date1904 }),
    show = (n: number): string => {
      const value = Number(n.toPrecision(14)),
        { text } = formats.show(value, totals.format)
      return /General|@/i.test(totals.format) ? formats.show(value, 'General', 12).text : text.trim()
    }
  const facts =
    totals.numbers === 0
      ? ([['Count', String(totals.filled)]] as const)
      : ([
          ['Average', show(totals.sum / totals.numbers)],
          ['Count', String(totals.filled)],
          ['Least', show(totals.least)],
          ['Most', show(totals.most)],
          ['Sum', show(totals.sum)],
        ] as const)
  return (
    <div className="ao-sums">
      {facts.map(([name, text]) => (
        <button
          key={name}
          type="button"
          title={`Copy the ${name.toLowerCase()}`}
          onClick={() => {
            const report = (): void => {
              view.say('Your browser does not let this page use the clipboard')
            }
            beginWith(
              asked(() => navigator.clipboard.writeText(text)),
              () => {
                view.say(`${name} copied`)
              },
              report,
            )
          }}
        >
          <span>{name}</span> {text}
        </button>
      ))}
    </div>
  )
}
const steps = [0.5, 0.75, 0.9, 1, 1.25, 1.5, 2, 3] as const
export function StatusLine({ view }: Open): ReactNode {
  const zoom = usePart(view.followers, 'state', () => view.zoom),
    percent = `${Math.round(zoom * 100)}%`
  return (
    <div data-round="bar" className="ao-status">
      <Mode view={view} />
      <Reach view={view} />
      <Sums view={view} />
      <div className="ao-zoom">
        <IconPress
          says="Zoom out"
          icon="minus"
          onPress={() => {
            view.setZoom(zoom - 0.1)
          }}
        />
        <Menu
          says="Zoom"
          shown={percent}
          items={steps.map((step) => ({
            says: `${Math.round(step * 100)}%`,
            on: Math.abs(step - zoom) < 0.005,
            onPress: () => {
              view.setZoom(step)
            },
          }))}
        />
        <IconPress
          says="Zoom in"
          icon="plus"
          onPress={() => {
            view.setZoom(zoom + 0.1)
          }}
        />
      </div>
    </div>
  )
}
