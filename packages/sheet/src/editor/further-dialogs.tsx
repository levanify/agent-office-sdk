import { useState, type ReactNode } from 'react'
import { chartKindNames, Chosen, Entry, Press, Question, usePart, usePartOfFile } from '@office/draw/editor'
import { chartKinds, isStock, validBins } from '@office/draw'
import { columnLetters, readSpot, writeBox } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import { addressOfBox, dataBox, placeSaid, withSheet } from './command-edits.ts'
import { useEditAsOpened, type Open } from './panel-fields.tsx'
import { addChart, goalSeek, setHyperlink, type ChartKindName } from './raw-edits.ts'
import { boxOfPick, currentPick, isInside, isOneCell } from './states/choosing.ts'

const close = (view: Open['view']): void => {
  view.openDialog(undefined)
}
const cancel = (view: Open['view']): ReactNode => (
  <Press
    says="Cancel"
    look="plain"
    onPress={() => {
      close(view)
    }}
  />
)
const oneCellIn = (text: string): boolean => {
  const box = readSpot(text.trim().replaceAll('$', ''))?.box
  return box !== undefined && box.fromRow === box.toRow && box.fromColumn === box.toColumn
}
const optionalNumber = (text: string): number | undefined => (text.trim() === '' ? undefined : Number(text))
export function GoalDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [result, setResult] = useState(() => {
      const { column, row } = view.state.choice.active
      return `${columnLetters(column)}${row}`
    }),
    [wanted, setWanted] = useState(''),
    [input, setInput] = useState(''),
    [minimum, low] = useState(''),
    [maximum, high] = useState(''),
    [difference, tolerance] = useState(''),
    [attempts, budget] = useState(''),
    number = Number(wanted.replaceAll(',', '').replace(/%$/, '')) / (wanted.trim().endsWith('%') ? 100 : 1),
    from = optionalNumber(minimum),
    to = optionalNumber(maximum),
    margin = optionalNumber(difference),
    tries = optionalNumber(attempts),
    ready =
      oneCellIn(result) &&
      oneCellIn(input) &&
      wanted.trim() !== '' &&
      Number.isFinite(number) &&
      (from === undefined || Number.isFinite(from)) &&
      (to === undefined || Number.isFinite(to)) &&
      (from === undefined || to === undefined || from <= to) &&
      (margin === undefined || (Number.isFinite(margin) && margin > 0)) &&
      (tries === undefined || (Number.isInteger(tries) && tries >= 1 && tries <= 1000))
  const go = (): void => {
    const limits = {
      ...(from === undefined ? {} : { from }),
      ...(to === undefined ? {} : { to }),
      ...(margin === undefined ? {} : { close: margin }),
      ...(tries === undefined ? {} : { tries }),
    }
    close(view)
    edit(
      [goalSeek(withSheet(view, result), number, withSheet(view, input), limits)],
      `Find ${input.toUpperCase()} for ${result.toUpperCase()}`,
    )
  }
  return (
    <Question
      title="Find an input for a result"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Find it" look="main" off={!ready} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Entry says="Make the result in" value={result} onChange={setResult} />
        <Entry says="Equal to" value={wanted} hint="1,000" onChange={setWanted} />
        <Entry says="By changing the number in" value={input} hint="B3" onChange={setInput} />
        <div className="ao-pair">
          <Entry says="Lowest input" value={minimum} onChange={low} hint="No minimum" />
          <Entry says="Highest input" value={maximum} onChange={high} hint="No maximum" />
        </div>
        <div className="ao-pair">
          <Entry says="Allowed difference" value={difference} onChange={tolerance} hint="Automatic" />
          <Entry says="Maximum attempts" value={attempts} onChange={budget} hint="200" />
        </div>
        <p className="ao-quiet">
          Leave limits blank to use defaults. The allowed difference must be positive. Choose 1 to 1,000 attempts.
        </p>
        <p className="ao-quiet">
          The search starts from the number that is there now. It may take a moment. If no number fits, we say so, and
          nothing changes
        </p>
      </div>
    </Question>
  )
}
export function LinkDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [old] = useState(() =>
      view.sheet.parts.links.find((l) => {
        const box = boxIn(view.sheet, l.area)
        return box !== undefined && isInside(box, view.state.choice.active)
      }),
    ),
    [kind, setKind] = useState<'web' | 'inside'>(old?.inside === true ? 'inside' : 'web'),
    [to, setTo] = useState<string>(old?.to ?? ''),
    [tip, setTip] = useState<string>(old?.tip ?? '')
  const address = usePart(view.followers, 'state', () => view.addressOf(currentPick(view.state.choice))),
    target = to.trim(),
    web = /^[a-z][a-z\d+.-]*:/i.test(target)
      ? target
      : target.includes('@') && !target.includes('/')
        ? `mailto:${target}`
        : `https://${target}`
  const go = (): void => {
    close(view)
    edit(
      [
        setHyperlink(address, {
          ...(kind === 'web' ? { to: web } : { place: placeSaid(view, target) }),
          ...(tip.trim() === '' ? {} : { tip: tip.trim() }),
        }),
      ],
      'Add a link',
    )
  }
  return (
    <Question
      title={old === undefined ? 'Add a link' : 'Change the link'}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          {old === undefined ? null : (
            <Press
              says="Remove the link"
              look="plain"
              onPress={() => {
                close(view)
                edit([setHyperlink(address, null)], 'Remove a link')
              }}
            />
          )}
          <Press says="Save" look="main" off={target === ''} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Chosen
          says="Leads to"
          value={kind}
          options={[
            { value: 'web', says: 'A web page or an email address' },
            { value: 'inside', says: 'A place in this file' },
          ]}
          onChoose={setKind}
        />
        <Entry
          says={kind === 'web' ? 'Address' : 'Cells or a name'}
          value={to}
          hint={kind === 'web' ? 'example.com' : 'Revenue!B12'}
          onChange={setTo}
        />
        <Entry says="Shown when somebody points at it" value={tip} onChange={setTip} />
      </div>
    </Question>
  )
}
export function ChartDialog({ view }: Open): ReactNode {
  const [box] = useState(() =>
      isOneCell(view.state.choice) ? dataBox(view) : boxOfPick(currentPick(view.state.choice)),
    ),
    [range, setRange] = useState(() => writeBox(box)),
    [kind, setKind] = useState<ChartKindName | 'histogram' | 'pareto' | 'box'>('column'),
    [title, setTitle] = useState(''),
    [picked, setPicked] = useState<'columns' | 'rows' | 'found'>('found'),
    prices = isStock(kind),
    guess = box.toColumn - box.fromColumn >= box.toRow - box.fromRow ? 'rows' : 'columns',
    series = picked === 'found' && !prices ? guess : picked
  const numbers = usePartOfFile(view.host, () =>
    Array.from({ length: Math.min(200, box.toRow - box.fromRow + 1) }, (_, r) => box.fromRow + r).some((row) =>
      Array.from({ length: Math.min(50, box.toColumn - box.fromColumn + 1) }, (_, c) => box.fromColumn + c).some(
        (column) => typeof shownValue(view.ground.cellAt(row, column)) === 'number',
      ),
    ),
  )
  const [bounds, setBounds] = useState(''),
    [count, setCount] = useState('5')
  const [median, setMedian] = useState<'include' | 'exclude'>('exclude')
  const snapshot = kind === 'histogram' || kind === 'pareto' || kind === 'box'
  const bins =
    bounds.trim() === '' ? Number(count) : bounds.split(',').map((b) => (b.trim() === '' ? Number.NaN : Number(b)))
  const area = readSpot(range)?.box
  const bad =
    area === undefined ||
    (snapshot &&
      ((area.fromColumn !== area.toColumn && area.fromRow !== area.toRow) || (kind !== 'box' && !validBins(bins))))
  const go = (): void => {
    const row = box.fromRow,
      column = Math.min(view.ground.columns, box.toColumn + 2)
    const on = addressOfBox(view, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }),
      source = withSheet(view, range)
    const edit =
      kind === 'box'
        ? { ...addChart(on, 'scatter', { series: [{ values: source }] }, title.trim()), snapshotBox: { median } }
        : snapshot
          ? addChart(
              on,
              kind === 'histogram' ? 'column' : 'combo',
              { series: [{ values: source }] },
              title.trim(),
              bins,
            )
          : addChart(on, kind, { range: source, ...(series === 'found' ? {} : { seriesIn: series }) }, title.trim())
    close(view)
    if (view.drawings.making([edit], 'Add a chart') && view.panel !== 'drawing') view.openPanel('drawing')
  }
  return (
    <Question
      title="Add a chart"
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Add" look="main" off={bad} onPress={go} />
        </>
      }
    >
      <div className="ao-stack">
        <Entry
          says={snapshot ? 'Sample cells' : 'Cells with the labels and the numbers'}
          value={range}
          onChange={setRange}
        />
        <Chosen
          says="Kind"
          value={kind}
          options={[
            ...chartKinds.map((value) => ({ value, says: chartKindNames[value] })),
            { value: 'histogram', says: 'Histogram' },
            { value: 'pareto', says: 'Pareto' },
            { value: 'box', says: 'Box and whisker' },
          ]}
          onChoose={setKind}
        />
        {kind === 'box' ? (
          <>
            <p className="ao-quiet">
              This snapshot uses editable scatter lines and outlier points. It keeps the current values when the sample
              changes.
            </p>
            <Chosen
              says="Median rule"
              value={median}
              options={[
                { value: 'exclude', says: 'Exclude the median from both halves' },
                { value: 'include', says: 'Include the median in both halves' },
              ]}
              onChoose={setMedian}
            />
            <p className="ao-quiet">
              The rule applies to odd samples. Whiskers stop at the last values within 1.5 times the interquartile
              range.
            </p>
            {bad ? <p role="alert">Choose a single row or column.</p> : null}
          </>
        ) : snapshot ? (
          <>
            <p className="ao-quiet">
              Choose one row or column of numbers. The chart saves the counts at this moment. Later changes to the
              sample do not change it.
            </p>
            <Entry says="Upper bounds" value={bounds} onChange={setBounds} hint="Optional, e.g. 0, 10, 25" />
            {bounds.trim() === '' ? (
              <Entry says="Number of bins" kind="number" value={count} onChange={setCount} />
            ) : (
              <p className="ao-quiet">
                Each bin includes its upper bound. The last bin counts everything above the final bound.
              </p>
            )}
            {bad ? (
              <p role="alert">Use one row or column and 1 to 512 bins or up to 511 increasing upper bounds.</p>
            ) : null}
          </>
        ) : (
          <Chosen
            says="Each series is in"
            value={series}
            options={[
              ...(prices ? [{ value: 'found' as const, says: 'Found from the headings' }] : []),
              { value: 'rows', says: 'A row' },
              { value: 'columns', says: 'A column' },
            ]}
            onChoose={setPicked}
          />
        )}
        <Entry says="Title" value={title} hint="Revenue grew every year" onChange={setTitle} />
        {numbers ? null : <p className="ao-quiet">There are no numbers in these cells yet</p>}
      </div>
    </Question>
  )
}
