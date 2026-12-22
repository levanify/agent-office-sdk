import { useState, type ClipboardEvent, type KeyboardEvent, type ReactNode } from 'react'
import { moveInGrid } from '../hooks/move-in-grid.ts'
import { IconPress, Press } from '../press.tsx'
import type { ChartFacts, GridOfChart } from './chart-facts.ts'

type Rows = readonly (readonly string[])[]
const changedRow = (row: readonly string[], at: number, text: string): readonly string[] =>
  row.map((c, i) => (i === at ? text : c))
export function pastedInto(rows: Rows, at: { readonly row: number; readonly column: number }, text: string): Rows {
  const wide = rows[0]?.length ?? 1,
    lines = text
      .replace(/\r\n?/g, '\n')
      .replace(/\n$/, '')
      .split('\n')
      .map((l) => l.split('\t')),
    count = Math.max(rows.length, at.row + lines.length)
  return Array.from({ length: count }, (_, r) =>
    Array.from({ length: wide }, (_c, c) => lines[r - at.row]?.[c - at.column] ?? rows[r]?.[c] ?? ''),
  )
}
interface ChartData {
  readonly grid: GridOfChart
  readonly links?: ChartFacts['links'] | undefined
}
interface GridProps extends ChartData {
  readonly off: boolean
  readonly onSave: (grid: GridOfChart) => boolean
}
function sameData(before: ChartData, grid: GridOfChart, links: ChartData['links']): boolean {
  return (
    (grid === before.grid || JSON.stringify(grid) === JSON.stringify(before.grid)) &&
    (links === before.links || JSON.stringify(links) === JSON.stringify(before.links))
  )
}
export function ChartGrid({ grid, links, off, onSave }: GridProps): ReactNode {
  const [draft, setDraft] = useState<{ readonly base: ChartData; readonly value: GridOfChart }>()
  const shown = draft?.value ?? grid,
    { heads, rows, fixedHeads, kind } = shown,
    changed = draft !== undefined
  const stale = changed && !sameData(draft.base, grid, links)
  const write = (value: GridOfChart): void => {
    setDraft({ base: draft?.base ?? { grid, links }, value })
  }
  const setRows = (next: Rows): void => {
    write({ ...shown, rows: next })
  }
  const setHead = (at: number, text: string): void => {
    write({ ...shown, heads: changedRow(heads, at, text) })
  }
  const keys = (event: KeyboardEvent<HTMLElement>): void => {
    if (event.key === 'Escape' && changed) {
      event.stopPropagation()
      setDraft(undefined)
    } else if (event.key === 'Enter' || event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault()
      moveInGrid(
        event.currentTarget,
        event.target,
        event.key === 'ArrowUp' || (event.key === 'Enter' && event.shiftKey) ? -1 : 1,
      )
    }
  }
  const paste = (event: ClipboardEvent, row: number, column: number): void => {
    const text = event.clipboardData.getData('text/plain')
    if (!/[\t\n\r]/.test(text.replace(/(?<![\r\n])[\r\n]+$/, ''))) return
    event.preventDefault()
    setRows(pastedInto(rows, { row, column }, text))
  }
  const save = (): void => {
    if (!off && !stale && onSave(shown)) setDraft(undefined)
  }
  return (
    <div className="ao-chart-data">
      <div className="ao-chart-grid" onKeyDown={keys}>
        <table>
          <thead>
            <tr>
              {heads.map((head, c) => (
                <th key={`h${c + 1}`} scope="col">
                  {fixedHeads || c === 0 ? (
                    <span>{head}</span>
                  ) : (
                    <input
                      aria-label={`Name of series ${c}`}
                      value={head}
                      disabled={off}
                      onChange={(event) => {
                        setHead(c, event.currentTarget.value)
                      }}
                    />
                  )}
                </th>
              ))}
              <th aria-label="Delete" />
            </tr>
          </thead>
          <tbody>
            {rows.map((row, r) => (
              <tr key={`r${r + 1}`}>
                {row.map((cell, c) => (
                  <td key={`c${c + 1}`}>
                    <input
                      aria-label={`${heads[c] === '' || heads[c] === undefined ? 'Label' : heads[c]}, row ${r + 1}`}
                      data-number={c > 0 ? 'yes' : undefined}
                      value={cell}
                      disabled={off}
                      onPaste={(event) => {
                        paste(event, r, c)
                      }}
                      onChange={(event) => {
                        setRows(rows.map((x, i) => (i === r ? changedRow(x, c, event.currentTarget.value) : x)))
                      }}
                    />
                  </td>
                ))}
                <td>
                  <IconPress
                    says={`Delete row ${r + 1}`}
                    icon="close"
                    off={off || rows.length < 2}
                    onPress={() => {
                      setRows(rows.filter((_, i) => i !== r))
                    }}
                  />
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="ao-sides">
        <Press
          says="Add a row"
          look="plain"
          off={off}
          onPress={() => {
            setRows([...rows, heads.map((_, c) => (kind === 'dots' && c === 0 ? (rows.at(-1)?.[0] ?? '') : ''))])
          }}
        />
        {fixedHeads ? null : (
          <Press
            says="Add a series"
            look="plain"
            off={off}
            onPress={() => {
              write({ ...shown, heads: [...heads, `Series ${heads.length}`], rows: rows.map((r) => [...r, '']) })
            }}
          />
        )}
      </div>
      {stale ? (
        <p className="ao-quiet" role="status">
          The chart data or spreadsheet link changed. Copy any edits you want to keep before loading the current
          numbers.
        </p>
      ) : null}
      {changed ? (
        <div className="ao-panel-buttons">
          <Press
            says={stale ? 'Load current numbers' : 'Put it back'}
            look="plain"
            onPress={() => {
              setDraft(undefined)
            }}
          />
          <Press says="Use these numbers" look="main" off={off || stale} onPress={save} />
        </div>
      ) : null}
    </div>
  )
}
