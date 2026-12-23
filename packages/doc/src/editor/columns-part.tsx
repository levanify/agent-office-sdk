import type { ReactNode } from 'react'
import type { Column } from '../model/measures.ts'
import { Amount, Part, Tick } from './panel-fields.tsx'

interface Columns {
  readonly columns: readonly Column[]
  readonly line: boolean
  readonly fixed: boolean
  readonly off: boolean
  readonly set: (how: Readonly<Record<string, unknown>>, says: string) => void
}
const least = 24
const rounded = (points: number): number => Math.round(points * 20) / 20

export function ColumnsPart({ columns, line, fixed, off, set }: Columns): ReactNode {
  const alone = columns.length < 2
  const keep = (next: readonly Column[], says: string): void => {
    set({ columns: next.map(({ width, after }) => ({ width: rounded(width), after: rounded(after) })) }, says)
  }
  const widen = (index: number, by: Partial<Column>): void => {
    const old = columns[index],
      other = index + 1 < columns.length ? index + 1 : index - 1
    if (old === undefined) return
    const added = (by.width ?? old.width) - old.width + (by.after ?? old.after) - old.after
    keep(
      columns.map((c, i) => (i === index ? { ...c, ...by } : i === other ? { ...c, width: c.width - added } : c)),
      'Width of a column',
    )
  }
  return (
    <Part title="Columns">
      <div className="ao-pair">
        <Amount
          says="How many"
          value={columns.length}
          off={off}
          least={1}
          most={8}
          onDone={(n) => {
            set({ columns: Math.round(n) }, 'Columns')
          }}
        />
        {fixed ? null : (
          <Amount
            says="Space between"
            value={columns[0]?.after ?? 0}
            unit="pt"
            off={off || alone}
            least={0}
            most={400}
            onDone={(between) => {
              set({ between }, 'Space between columns')
            }}
          />
        )}
      </div>
      {alone ? null : (
        <Tick
          says="Columns of the same width"
          on={!fixed}
          off={off}
          onTurn={(same) => {
            if (same) set({ columns: columns.length, between: columns[0]?.after ?? 36 }, 'Columns of the same width')
            else keep(columns, 'Columns of their own width')
          }}
        />
      )}
      {fixed
        ? columns.map(({ width, after }, i) => (
            <div key={`${i} of ${columns.length}`} className="ao-pair">
              <Amount
                says={`Width of column ${i + 1}`}
                value={width}
                unit="pt"
                off={off}
                least={least}
                most={1584}
                onDone={(next) => {
                  if (rounded(next) !== rounded(width)) widen(i, { width: next })
                }}
              />
              {i + 1 === columns.length ? null : (
                <Amount
                  says={`Space after column ${i + 1}`}
                  value={after}
                  unit="pt"
                  off={off}
                  least={0}
                  most={400}
                  onDone={(next) => {
                    if (rounded(next) !== rounded(after)) widen(i, { after: next })
                  }}
                />
              )}
            </div>
          ))
        : null}
      <Tick
        says="A line between them"
        on={line}
        off={off || alone}
        onTurn={(on) => {
          set({ line: on }, 'Line between columns')
        }}
      />
    </Part>
  )
}
