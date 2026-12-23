import { isRefusal } from '@office/core'
import { duplicateRows } from '../model/duplicate-rows.ts'
import { planSplit } from '../model/split-fields.ts'
import { largest } from '../model/extremes.ts'
import { useState, type ReactNode } from 'react'
import { Chosen, Entry, Press, Question, Tick, useRead } from '@office/draw/editor'
import { columnLetters, writeBox } from '../model/address.ts'
import { addressOfBox, dataBox, hasHeadings } from './command-edits.ts'
import { useEditAsOpened, type Open, close, cancel } from './panel-fields.tsx'
import { removeDuplicates, sort, splitText } from './raw-edits.ts'
import { shownText } from './read-aloud.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'

interface Level {
  readonly id: number
  readonly column: string
  readonly way: 'up' | 'down'
  readonly part?: 'value' | 'fill' | 'font'
  readonly colour?: string
}
export function DuplicateDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view),
    [box] = useState(() => dataBox(view))
  const width = box.toColumn - box.fromColumn + 1
  const [columns, setColumns] = useState(() =>
    width > 64 ? '' : Array.from({ length: width }, (_, i) => columnLetters(box.fromColumn + i)).join(', '),
  )
  const [headings, setHeadings] = useState(true),
    [matchCase, setMatchCase] = useState(false),
    [last, setLast] = useState(false)
  const keys = columns.split(/[,\s]+/).filter((k) => k !== '')
  const options = { keys, headings, matchCase, keep: last ? 'last' : 'first' } as const
  const plan = useRead(view.host, () => duplicateRows(view.sheet, box, options))
  const go = (): void => {
    if (edit([removeDuplicates(addressOfBox(view, box), options)], 'Remove duplicate rows')) close(view)
  }
  return (
    <Question
      title={`Remove duplicates in ${writeBox(box)}`}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press
            says="Delete duplicate rows"
            off={isRefusal(plan) || plan.removed.length === 0}
            look="main"
            onPress={go}
          />
        </>
      }
    >
      <Entry says="Key columns (letters separated by commas)" value={columns} onChange={setColumns} />
      <Tick says="The first row holds headings" on={headings} onTurn={setHeadings} />
      <Tick says="Match case" on={matchCase} onTurn={setMatchCase} />
      <Tick says="Keep the last occurrence" on={last} onTurn={setLast} />
      {isRefusal(plan) ? (
        <p role="alert">{plan.message}</p>
      ) : (
        <>
          <p>{plan.removed.length} whole rows will be deleted, including any hidden matches.</p>
          {plan.removed.length === 0 ? null : (
            <table>
              <thead>
                <tr>
                  <th>Delete row</th>
                  <th>Keep row</th>
                </tr>
              </thead>
              <tbody>
                {plan.removed.slice(0, 10).map((f) => (
                  <tr key={f.id}>
                    <td>{f.row}</td>
                    <td>{f.kept}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
          {plan.removed.length > 10 ? <p>Showing the first ten matches.</p> : null}
        </>
      )}
    </Question>
  )
}
export function SplitDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [box] = useState(() => boxOfPick(currentPick(view.state.choice)))
  const [delimiter, setDelimiter] = useState(','),
    [quote, setQuote] = useState('"'),
    [destination, setDestination] = useState(''),
    [overwrite, setOverwrite] = useState(false)
  const options = { delimiter, quote, ...(destination === '' ? {} : { destination }) }
  const plan = useRead(view.host, () => planSplit(view.sheet, box, options))
  const blocked = isRefusal(plan) ? [] : plan.fields.filter((f) => f.collision)
  const go = (): void => {
    if (edit([splitText(addressOfBox(view, box), options, overwrite)], 'Split text into columns')) close(view)
  }
  const at = (f: { readonly column: number; readonly row: number }): string => columnLetters(f.column) + f.row
  return (
    <Question
      title={`Split ${writeBox(box)} into columns`}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Split" off={isRefusal(plan) || (blocked.length > 0 && !overwrite)} look="main" onPress={go} />
        </>
      }
    >
      <div className="ao-pair">
        <Entry
          says="Delimiter"
          value={delimiter}
          onChange={(value) => {
            setDelimiter(value)
            setOverwrite(false)
          }}
        />
        <Entry
          says="Quote character"
          value={quote}
          onChange={(value) => {
            setQuote(value)
            setOverwrite(false)
          }}
        />
      </div>
      <Entry
        says="Destination cell (blank for in place)"
        value={destination}
        onChange={(value) => {
          setDestination(value)
          setOverwrite(false)
        }}
      />
      {isRefusal(plan) ? (
        <p role="alert">{plan.message}</p>
      ) : (
        <>
          <p>
            {plan.fields.length} fields · Preview of the first {Math.min(8, plan.fields.length)}
          </p>
          <table>
            <tbody>
              {plan.fields.slice(0, 8).map((f) => (
                <tr key={at(f)}>
                  <th>{at(f)}</th>
                  <td>{f.text === '' ? '(empty)' : f.text.slice(0, 80)}</td>
                  <td>{f.collision ? 'Occupied' : ''}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {blocked.length > 0 ? (
            <Tick
              says={`Overwrite ${blocked.length} occupied cells (${blocked.slice(0, 6).map(at).join(', ')}${blocked.length > 6 ? '…' : ''})`}
              on={overwrite}
              onTurn={setOverwrite}
            />
          ) : null}
        </>
      )}
    </Question>
  )
}
export function SortDialog({ view }: Open): ReactNode {
  const edit = useEditAsOpened(view)
  const [box] = useState(() => dataBox(view)),
    [headings, setHeadings] = useState(() => hasHeadings(view, box)),
    columns = Array.from({ length: Math.min(200, box.toColumn - box.fromColumn + 1) }, (_, i) => box.fromColumn + i)
  const [levels, setLevels] = useState<readonly Level[]>(() => [
    {
      id: 0,
      column: columnLetters(Math.min(box.toColumn, Math.max(box.fromColumn, view.state.choice.active.column))),
      way: 'up',
    },
  ])
  const options = useRead(view.host, () =>
      columns.map((c) => {
        const named = headings ? shownText(view, box.fromRow, c) : ''
        return { value: columnLetters(c), says: named === '' ? `Column ${columnLetters(c)}` : named }
      }),
    ),
    change = (id: number, to: Partial<Level>): void => {
      setLevels(levels.map((l) => (l.id === id ? { ...l, ...to } : l)))
    }
  const go = (): void => {
    close(view)
    edit(
      [
        sort(
          addressOfBox(view, box),
          levels.map((l) => ({
            column: l.column,
            descending: l.way === 'down',
            ...(l.part === 'fill'
              ? { fill: l.colour ?? '#ffc000' }
              : l.part === 'font'
                ? { font: l.colour ?? '#ffc000' }
                : {}),
          })),
          headings,
        ),
      ],
      'Sort',
    )
  }
  return (
    <Question
      title={`Sort ${writeBox(box)}`}
      onLeave={() => {
        close(view)
      }}
      buttons={
        <>
          {cancel(view)}
          <Press says="Sort" look="main" onPress={go} />
        </>
      }
    >
      <Tick says="The first row holds headings" on={headings} onTurn={setHeadings} />
      <div className="ao-levels">
        {levels.map((l, i) => {
          const part = l.part ?? 'value',
            byColour = part !== 'value'
          return (
            <div key={l.id} className="ao-stack">
              <div className="ao-level">
                <Chosen
                  says={i === 0 ? 'Sort by' : 'Then by'}
                  value={l.column}
                  options={options}
                  onChoose={(column) => {
                    change(l.id, { column })
                  }}
                />
                <Chosen
                  says="Order"
                  value={l.way}
                  options={[
                    { value: 'up', says: byColour ? 'Matches first' : 'Small to large' },
                    { value: 'down', says: byColour ? 'Matches last' : 'Large to small' },
                  ]}
                  onChoose={(way) => {
                    change(l.id, { way })
                  }}
                />
                <Press
                  says="Remove"
                  look="plain"
                  off={levels.length === 1}
                  onPress={() => {
                    setLevels(levels.filter((x) => x.id !== l.id))
                  }}
                />
              </div>
              <div className="ao-pair">
                <Chosen
                  says="Sort on"
                  value={part}
                  options={[
                    { value: 'value', says: 'Value' },
                    { value: 'fill', says: 'Displayed fill colour' },
                    { value: 'font', says: 'Displayed font colour' },
                  ]}
                  onChoose={(part) => {
                    change(l.id, { part })
                  }}
                />
                {byColour ? (
                  <label className="ao-field">
                    Match colour
                    <input
                      type="color"
                      value={l.colour ?? '#ffc000'}
                      onChange={(event) => {
                        change(l.id, { colour: event.currentTarget.value })
                      }}
                    />
                  </label>
                ) : null}
              </div>
            </div>
          )
        })}
      </div>
      <Press
        says="Add a column"
        icon="plus"
        off={levels.length >= 64}
        onPress={() => {
          setLevels([
            ...levels,
            {
              id:
                largest(
                  levels.map((l) => l.id),
                  0,
                ) + 1,
              column: columnLetters(
                columns.find((c) => !levels.some((l) => l.column === columnLetters(c))) ?? box.fromColumn,
              ),
              way: 'up',
            },
          ])
        }}
      />
    </Question>
  )
}
