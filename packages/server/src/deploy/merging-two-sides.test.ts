import { Effect } from 'effect'
import { beforeAll, describe, expect, it } from 'vitest'
import type { RawEdit } from '@office/core'
import { cellAt, type Choice, type Found } from '../artifacts/merged-parts.ts'
import type { Served } from '../artifacts/open-file.ts'
import { Copy, merged } from '../artifacts/two-sides.ts'
import { joinedTypes } from './joined-types.ts'
import { answers, startOfEach } from './merge-answers.data.ts'
import { baseSheet, faultIn, randomFrom, tried } from './random-pairs.ts'

const typed = (text: string): string | number =>
  text.startsWith('=') || text === '' || Number.isNaN(Number(text)) ? text : Number(text)
function editOf(said: string): RawEdit {
  const [, gone] = /^-([\d:]+)$/.exec(said) ?? [],
    [, left] = /^-([A-Z])$/.exec(said) ?? [],
    [, above, row] = /^\+(\d+)(?::(.*))?$/.exec(said) ?? [],
    [, before] = /^\+([A-Z])$/.exec(said) ?? [],
    [, how, from, to] = /^([>=])(.+)@(.+)$/.exec(said) ?? []
  if (gone !== undefined) return { edit: 'deleteRows', rows: `Plan!${gone.includes(':') ? gone : `${gone}:${gone}`}` }
  if (left !== undefined) return { edit: 'deleteColumns', columns: `Plan!${left}:${left}` }
  if (above !== undefined)
    return {
      edit: 'insertRows',
      before: `Plan!${above}`,
      ...(row === undefined ? { count: 1 } : { values: [row.split(',').map(typed)] }),
    }
  if (before !== undefined) return { edit: 'insertColumns', before: `Plan!${before}`, count: 1 }
  if (from !== undefined && to !== undefined)
    return { edit: how === '>' ? 'moveCells' : 'copyCells', from: `Plan!${from}`, to: `Plan!${to}` }
  if (said.endsWith('~')) return { edit: 'clearCells', range: `Plan!${said.slice(0, -1)}`, what: 'content' }
  if (said.endsWith('%')) return { edit: 'setStyle', range: `Plan!${said.slice(0, -1)}`, numberFormat: '0.0%' }
  const at = said.indexOf('=')
  return { edit: 'setCells', at: `Plan!${said.slice(0, at)}`, values: [[typed(said.slice(at + 1))]] }
}
const words = (text = ''): readonly string[] => text.split(' ').filter((w) => w !== '')

describe('a merge of two sides', () => {
  let type: Served, start: Uint8Array
  beforeAll(async () => {
    const found = (await Effect.runPromise(joinedTypes(new URL('../../../draw/fonts/', import.meta.url)))).find(
      (t) => t.name === 'spreadsheet',
    )
    if (found === undefined) throw new Error('There are no spreadsheets here')
    type = found
    const first = new Copy(type, type.empty('Book'), 'ann')
    if (
      !first.edits({ edit: 'renameSheet', sheet: 'Sheet1', name: 'Plan' }) ||
      !first.edits({ edit: 'setCells', at: 'Plan!A1', values: startOfEach })
    )
      throw new Error('The first file cannot be made')
    start = first.held.file.save()
  })
  const both = (mine: string, its: string, side: Choice): { readonly main: Copy; readonly seen: readonly Found[] } => {
    const main = new Copy(type, start, 'mia'),
      branch = new Copy(type, start, 'ben')
    for (const [copy, said] of [
      [main, mine],
      [branch, its],
    ] as const)
      for (const one of said.split(', ').filter((w) => w !== ''))
        if (!copy.edits(editOf(one))) throw new Error(`This cannot be done: ${one}`)
    const { pieces, answers: given } = merged(main, branch, ({ sides: { choices } }) =>
      choices.includes(side) ? side : (choices[0] ?? side),
    )
    if (pieces.length > 0) main.takes(pieces.map((p) => p.edit))
    return { main, seen: given.map((a) => a.found) }
  }
  const valueAt = ({ held }: Copy, at: string): string => {
    const cell = cellAt(held, held.file.placeOf(`Plan!${at}`))
    return String(cell?.error ?? cell?.value ?? '')
  }
  const shown = (seen: readonly Found[], sides: number): readonly string[] =>
    seen
      .filter((f) => f.sides.choices.length === sides)
      .flatMap((f) => f.shownAt.split(', '))
      .map((at) => at.replace('Plan!', ''))

  for (const [group, { turned: side, pairs }] of Object.entries(answers))
    it.each(pairs)(`${group}: %s`, (line) => {
      const [mine = '', its = '', marks, gives = ''] = line.split('|').map((part) => part.trim()),
        asked = words(marks)
          .filter((m) => m.startsWith('?'))
          .map((m) => m.slice(1)),
        told = words(marks)
          .filter((m) => m.startsWith('!'))
          .map((m) => m.slice(1))
      const wanted = [...gives.matchAll(/([A-Z]+\d+)=(.*?)(?= [A-Z]+\d+=|$)/g)].map(([, at = '', value = '']) => [
          at,
          value,
        ]),
        there = both(mine, its, 'draft')
      expect(shown(there.seen, 2).toSorted()).toEqual(asked.toSorted())
      expect(shown(there.seen, 1)).toEqual(expect.arrayContaining(told))
      expect(wanted.map(([at = '']) => [at, valueAt(there.main, at)])).toEqual(wanted)
      if (side === 'not compared') return
      const turned = both(its, mine, side),
        isAsked = asked.length + told.length > 0
      expect(wanted.map(([at = '']) => [at, valueAt(turned.main, at)])).toEqual(wanted)
      expect(isAsked ? turned.seen.length > 0 : shown(turned.seen, 2).length === 0).toBe(true)
    })
  it.each([2178, 2388, 2429, 2581, 3233, 6276, 8459])(
    'E09 tells what was once lost without a word, or shown at the place it has only after the merge, in pair %i',
    (seed) => {
      expect(faultIn(type, baseSheet(type), seed)).toBeUndefined()
    },
  )
  it.each<readonly [string, readonly RawEdit[], readonly RawEdit[]]>([
    [
      'a look leaves the file as it is after a sort',
      [{ edit: 'insertRows', before: 'Plan!3', values: [['APAC', 30, 1]] }],
      [
        { edit: 'deleteColumns', columns: 'Plan!B:B' },
        { edit: 'sort', range: 'Plan!A2:C4', headings: false, by: [{ column: 'B', descending: true }] },
      ],
    ],
    [
      'two new lines that reach one total',
      [{ edit: 'setCells', at: 'Detail!C3', values: [['=SUM(B2:B4)']] }],
      [
        { edit: 'insertRows', before: 'Detail!3', values: [['LATAM', 5, 6]] },
        { edit: 'insertRows', before: 'Detail!4', values: [['APAC', 7, 8]] },
      ],
    ],
    [
      'a formula that runs in a circle after the merge',
      [{ edit: 'setCells', at: 'Plan!B6', values: [['=100/B7']] }],
      [{ edit: 'fillCells', range: 'Plan!B6:C8', direction: 'down' }],
    ],
    [
      'an error that is another one after the merge',
      [
        { edit: 'setCells', at: 'Plan!C3', values: [['=B4+1']] },
        { edit: 'setCells', at: 'Plan!B6', values: [['=100/B7']] },
      ],
      [
        { edit: 'deleteColumns', columns: 'Plan!B:B' },
        { edit: 'fillCells', range: 'Plan!B6:C8', direction: 'down' },
        { edit: 'setCells', at: 'Plan!C6', values: [['=100/C5']] },
      ],
    ],
    [
      'a look leaves a result without a value without one',
      [{ edit: 'setCells', at: 'Detail!B2', values: [['=100/B5']] }],
      [
        { edit: 'deleteRows', rows: 'Detail!2:3' },
        { edit: 'setStyle', range: 'Detail!B3:C3', numberFormat: '#,##0,' },
      ],
    ],
    [
      'numbers put in between cells that the other side empties',
      [{ edit: 'clearCells', range: 'Detail!B4:C5', what: 'content' }],
      [{ edit: 'insertRows', before: 'Detail!5', values: [['APAC', 54, 36]] }],
    ],
    [
      'a name written before the row was moved away',
      [{ edit: 'insertColumns', before: 'Plan!C', count: 1 }],
      [
        { edit: 'setCells', at: 'Plan!A4', values: [['Other']] },
        { edit: 'moveCells', from: 'Plan!A4:C4', to: 'Plan!A10' },
      ],
    ],
  ])('E09 E14 the review ends and says what both come to: %s', (_says, ours, theirs) => {
    for (const seed of [1, 2, 3, 4, 5, 6])
      expect(tried(type, { before: baseSheet(type), ours, theirs }, randomFrom(seed * 7_919)).faults).toEqual([])
  })
  it('E09 E14 changes nothing that nobody was told, in any order, and gives what a full calculation gives', () => {
    const before = baseSheet(type)
    expect(
      Array.from({ length: 150 }, (_, i) => faultIn(type, before, 20_000 + i)).filter((f) => f !== undefined),
    ).toEqual([])
  }, 120_000)
})
