import { useState, type ReactNode } from 'react'
import { Press } from '@office/draw/editor'
import { columnLetters } from '../model/table-grid.ts'
import type { TableSort } from '../model/table-sort.ts'
import { Amount, Chosen, Part } from './panel-fields.tsx'

interface Options {
  readonly initialColumn: number
  readonly columns: number
  readonly rows: number
  readonly initialHeadings: number
  readonly off: boolean
  readonly apply: (sort: TableSort) => void
}
type Key = TableSort['columns'][number]
const formats = [
  { value: 'en-US', says: '1,234.50' },
  { value: 'de-DE', says: '1.234,50' },
  { value: 'fr-FR', says: '1 234,50' },
] as const
const kinds = [
  { value: 'auto', says: 'Automatic' },
  { value: 'number', says: 'Number' },
  { value: 'text', says: 'Text' },
] as const
const directions = [
  { value: 'ascending', says: 'Ascending' },
  { value: 'descending', says: 'Descending' },
] as const
export function SortRows({ initialColumn, columns, rows, initialHeadings, off, apply }: Options): ReactNode {
  const [locale, setLocale] = useState<NonNullable<TableSort['locale']>>('en-US')
  const [header, setHeader] = useState(initialHeadings)
  const [keys, setKeys] = useState<Key[]>([{ column: initialColumn, direction: 'ascending', type: 'auto' }])
  const choices = Array.from({ length: columns }, (_, i) => ({
    value: String(i + 1),
    says: 'Column ' + columnLetters(i),
  }))
  const unused = choices.find((c) => !keys.some((k) => k.column === Number(c.value)))
  const run = (direction: Key['direction']) =>
    apply({ header, locale, columns: keys.map((k, i) => (i === 0 ? { ...k, direction } : k)) })
  return (
    <Part title="Sort rows">
      <Chosen says="Number format" value={locale} options={formats} off={off} onChoose={setLocale} />
      <Amount
        says="Keep top rows"
        least={initialHeadings}
        most={rows - 1}
        value={header}
        off={off}
        onDone={(value) => setHeader(Math.round(value))}
      />
      {keys.map((key, i) => {
        const update = (change: Partial<Key>) =>
          setKeys(keys.map((item, j) => (i === j ? { ...item, ...change } : item)))
        return (
          <div className="ao-stack" key={key.column}>
            <Chosen
              says={i === 0 ? 'Sort by' : 'Then by'}
              options={choices.filter(
                (c) => Number(c.value) === key.column || !keys.some((k) => k.column === Number(c.value)),
              )}
              value={String(key.column)}
              off={off}
              onChoose={(v) => update({ column: Number(v) })}
            />
            <Chosen
              says="Compare as"
              options={kinds}
              value={key.type ?? 'auto'}
              off={off}
              onChoose={(type) => update({ type })}
            />
            {i === 0 ? null : (
              <>
                <Chosen
                  says="Direction"
                  value={key.direction}
                  options={directions}
                  off={off}
                  onChoose={(direction) => update({ direction })}
                />
                <Press
                  says={'Remove column ' + columnLetters(key.column)}
                  look="plain"
                  off={off}
                  onPress={() => setKeys(keys.filter((k) => k !== key))}
                />
              </>
            )}
          </div>
        )
      })}
      {unused === undefined ? null : (
        <Press
          says="Add sort column"
          look="plain"
          off={off}
          onPress={() => setKeys([...keys, { column: Number(unused.value), direction: 'ascending', type: 'auto' }])}
        />
      )}
      <Press says="Sort ascending" look="plain" off={off || header >= rows} onPress={() => run('ascending')} />
      <Press says="Sort descending" look="plain" off={off || header >= rows} onPress={() => run('descending')} />
    </Part>
  )
}
