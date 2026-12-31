import { useState, type ReactNode } from 'react'
import { Effect, Schema } from 'effect'
import { Entry, Press, setChartData } from '@office/draw/editor'
import { asked, beginWith, type Asked } from '@office/draw/editor/effect'
import type { DeckView } from './deck-view.ts'
import { addChart } from './raw-edits.ts'

interface Ranges {
  readonly name: string
  readonly x: string
  readonly y: string
  readonly size: string
  readonly ids: string
  readonly texts: string
}
const empty = (name: string): Ranges => ({ name, x: '', y: '', size: '', ids: '', texts: '' })
const Read = Schema.Struct({
  revision: Schema.Finite,
  next: Schema.optional(Schema.Unknown),
  cells: Schema.Array(
    Schema.Array(
      Schema.Struct({
        value: Schema.optional(Schema.Union([Schema.Finite, Schema.String, Schema.Boolean, Schema.Null])),
        state: Schema.String,
      }),
    ),
  ),
})
type Preview = {
  readonly key: string
  readonly revision?: number
  readonly lines: readonly (readonly string[])[]
  readonly status: string
}
type Kind = 'scatter' | 'bubble'

function sample(view: DeckView, id: string, points: readonly Ranges[], kind: Kind, key: string): Asked<Preview> {
  return Effect.gen(function* () {
    const lines: string[][] = []
    let revision: number | undefined
    for (const group of points) {
      const ranges = [
        group.x,
        group.y,
        ...(kind === 'bubble' ? [group.size] : []),
        ...(group.texts !== '' ? [group.texts] : []),
        ...(group.ids !== '' ? [group.ids] : []),
      ]
      const reads = yield* Effect.forEach(
        ranges,
        (place) => asked(() => view.host.ask('fetch', { id, what: 'content', place, limit: 5 }, Read)),
        { concurrency: 'unbounded' },
      )
      revision ??= reads[0]?.revision
      if (reads.some((r) => r.revision !== revision))
        return { key, lines: [], status: 'The spreadsheet changed. Preview again.' }
      const columns = reads.map((r) => r.cells.flat().slice(0, 5))
      if (reads.some(({ cells }) => cells.length > 1 && cells.some((row) => row.length > 1)))
        return { key, lines: [], status: 'Choose a single row or column per field.' }
      if (columns.some((c) => c.length !== columns[0]?.length))
        return { key, lines: [], status: 'Choose ranges with the same number of points.' }
      for (const [i] of (columns[0] ?? []).entries()) {
        const row = columns.map((column) => column[i])
        if (
          row.some(
            (cell, j) =>
              j < (kind === 'bubble' ? 3 : 2) &&
              (typeof cell?.value !== 'number' || !['typed', 'calculated', 'saved'].includes(cell.state)),
          )
        )
          return { key, lines: [], status: 'Use current numeric cells for X, Y and size. Leave out headers.' }
        const offset = kind === 'bubble' ? 3 : 2
        const values = row.map((cell) => String(cell?.value ?? ''))
        lines.push([
          group.name,
          ...values.slice(0, offset),
          group.texts === '' ? '' : (values[offset] ?? ''),
          group.ids === '' ? '' : (values.at(-1) ?? ''),
        ])
      }
    }
    if (revision === undefined) return { key, lines: [], status: 'No spreadsheet revision received. Preview again.' }
    return { key, lines, revision, status: 'Showing up to five points per group from revision ' + revision }
  })
}

export function PointLinks({
  view,
  kind,
  file,
  chart,
}: {
  readonly view: DeckView
  readonly kind: Kind
  readonly file: string
  readonly chart: string | undefined
}): ReactNode {
  const [groups, setGroups] = useState<readonly Ranges[]>(() => {
    const found = chart === undefined ? undefined : view.facts.chart?.series
    return found === undefined || found.length === 0 ? [empty('Series 1')] : found.map((s) => empty(s.name))
  })
  const [preview, setPreview] = useState<Preview>()
  const change = (i: number, patch: Partial<Ranges>): void => {
    setGroups(groups.map((g, n) => (n === i ? { ...g, ...patch } : g)))
  }
  const points = groups.map(({ name, x, y, size, texts, ids }) => ({
    name: name.trim(),
    x: x.trim(),
    y: y.trim(),
    size: size.trim(),
    texts: texts.trim(),
    ids: ids.trim(),
  }))
  const key = JSON.stringify([file, points, kind]),
    current = preview?.key === key ? preview : undefined
  const ready =
    file !== '' &&
    points.every((p) => p.name !== '' && p.x !== '' && p.y !== '' && (kind !== 'bubble' || p.size !== ''))
  const show = (): void => {
    setPreview({ key, status: 'Reading points…', lines: [] })
    const report = (): void => {
      setPreview({ key, status: 'Could not read these cells. Check your access and the ranges.', lines: [] })
    }
    beginWith(sample(view, file, points, kind, key), setPreview, report)
  }
  const apply = (): void => {
    const data = {
      artifact: file,
      sourceRevision: current?.revision,
      points: points.map(({ name, x, y, size, texts, ids }) => ({
        name,
        x,
        y,
        ...(kind === 'bubble' ? { size } : {}),
        ...(ids !== '' ? { ids } : {}),
        ...(texts !== '' ? { texts } : {}),
      })),
    }
    view.openDialog(undefined)
    if (chart !== undefined) view.edit([setChartData(chart, data)], 'Link chart points')
    else if (view.editNew([addChart(view.choice.slide, kind, data, '')], 'Add linked points') && view.panel !== 'chart')
      view.openPanel('chart')
  }
  return (
    <>
      {groups.map((group, i) => (
        <fieldset key={i} className="ao-stack">
          <legend>Point group {i + 1}</legend>
          <Entry
            says="Group name"
            value={group.name}
            onChange={(name) => {
              change(i, { name })
            }}
          />
          <div className="ao-pair">
            <Entry
              says="X values"
              value={group.x}
              hint="Sheet1!B2:B6"
              onChange={(x) => {
                change(i, { x })
              }}
            />
            <Entry
              says="Y values"
              value={group.y}
              hint="Sheet1!C2:C6"
              onChange={(y) => {
                change(i, { y })
              }}
            />
          </div>
          {kind === 'bubble' ? (
            <Entry
              says="Bubble sizes"
              value={group.size}
              hint="Sheet1!D2:D6"
              onChange={(size) => {
                change(i, { size })
              }}
            />
          ) : null}
          <Entry
            says="Point labels"
            value={group.texts}
            hint="Optional"
            onChange={(texts) => {
              change(i, { texts })
            }}
          />
          <Entry
            says="Point IDs"
            value={group.ids}
            hint="Optional unique IDs that follow sorted rows"
            onChange={(ids) => {
              change(i, { ids })
            }}
          />
          {groups.length > 1 ? (
            <Press
              says="Remove group"
              look="plain"
              onPress={() => {
                setGroups(groups.filter((_, n) => i !== n))
              }}
            />
          ) : null}
        </fieldset>
      ))}
      <div className="ao-row">
        <Press
          says="Add group"
          look="plain"
          off={groups.length >= 255}
          onPress={() => {
            setGroups([...groups, empty('Series ' + (groups.length + 1))])
          }}
        />
        <Press says="Preview points" off={!ready} onPress={show} />
        <Press says="Link" look="main" off={!ready || current?.lines.length === 0} onPress={apply} />
      </div>
      {current === undefined ? null : (
        <>
          <p role="status">{current.status}</p>
          {current.lines.length === 0 ? null : (
            <table>
              <thead>
                <tr>
                  <th>Group</th>
                  <th>X</th>
                  <th>Y</th>
                  {kind === 'bubble' ? <th>Size</th> : null}
                  <th>Label</th>
                  <th>ID</th>
                </tr>
              </thead>
              <tbody>
                {current.lines.map((line, i) => (
                  <tr key={i}>
                    {line.map((cell, j) => (
                      <td key={j}>{cell}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </>
      )}
    </>
  )
}
