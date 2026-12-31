import { Schema } from 'effect'
import { Address, Amount, ArtifactId, isRefusal, type Context, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
function value<T>(reply: T | Refusal): T {
  if (isRefusal(reply)) throw new Error(reply.message)
  return reply
}
it('S22 L04 refreshes selected workbook links atomically and leaves unconfirmed or unavailable results unchanged [cap:SH-47]', () => {
  let count = 0,
    revision = 1
  let second: 'current' | 'old' | 'gone' | 'offline' = 'current'
  const linked: Context['linked'] = (artifact, address) => {
    const state = artifact === 'a_other' ? second : 'current'
    if (state === 'gone') return 'gone'
    if (state === 'offline') return undefined
    const amount = revision * (artifact === 'a_other' ? 10 : 2)
    return {
      artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
      address: Schema.decodeUnknownSync(Address)(address),
      revision,
      mark: 'v' + revision,
      old: state === 'old',
      rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(amount) }]],
      shown: [[String(amount)]],
      format: undefined,
    }
  }
  const host = {
    context: () => ({
      now: '2026-12-20T11:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'item' + ++count },
      linked,
      upload: () => undefined,
    }),
  }
  const book = workbooks.create('Budget', host)
  try {
    value(
      book.edit([
        { edit: 'linkTo', at: 'Sheet1!A1', artifact: 'a_local', address: 'Model!B3' },
        { edit: 'linkTo', at: 'Sheet1!B1', artifact: 'a_other', address: 'Model!C3' },
        { edit: 'setCells', at: 'Sheet1!C1', values: [['=A1+B1']] },
      ]),
    )
    const total = () => value(value(book.range('Sheet1!C1')).read()).cells[0]?.[0]?.value
    const ids = value(book.sources()).links.map((link) => link.id)
    const initial = book.revision
    const update = (links: readonly string[]) => book.editAt(initial, [{ edit: 'updateLinks', links: [...links] }])
    expect(total()).toBe(12)
    revision = 2
    for (const state of ['old', 'gone', 'offline'] as const) {
      second = state
      expect(update(ids)).toHaveProperty('refused', state === 'old' ? 'unconfirmed' : 'missing_number')
      expect(book.revision).toBe(initial)
      expect(total()).toBe(12)
    }
    value(update(ids.slice(0, 1)))
    expect(total()).toBe(14)
    expect(value(book.sources()).links).toMatchObject([
      { state: 'current', revision: 2 },
      { state: 'not_checked_yet', revision: 1 },
    ])
    second = 'current'
    expect(update(ids)).toHaveProperty('refused', 'changed_since')
    expect(total()).toBe(14)
    value(book.edit([{ edit: 'updateLinks', links: ids.slice(1) }]))
    expect(total()).toBe(24)
    value(book.undo())
    expect(total()).toBe(14)
    value(book.redo())
    expect(total()).toBe(24)
    const copy = workbooks.open(value(book.save()), host)
    try {
      expect(value(copy.sources()).links).toMatchObject([
        { state: 'current', revision: 2 },
        { state: 'current', revision: 2 },
      ])
    } finally {
      copy.dispose()
    }
  } finally {
    book.dispose()
  }
})
