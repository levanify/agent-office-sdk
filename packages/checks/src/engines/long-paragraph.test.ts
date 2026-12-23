import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { odtFixture } from './odt-fixture.ts'

function value<T>(item: T | Refusal): T {
  if (isRefusal(item)) throw new Error(item.message)
  return item
}
it('F04 opens and copies one ODT paragraph with 10,000 separate runs without a growing scan [cap:DO-70]', () => {
  const spans = '<x:span x:style-name="T1">a</x:span> '.repeat(10_000)
  const bytes = odtFixture({ body: `<x:p>${spans}</x:p>` })
  const began = performance.now()
  const session = value(documents.importOffice(bytes, 'Long.odt', { context: shelfContext }))
  try {
    expect(value(session.exportAs('odt')).bytes.length).toBeGreaterThan(1000)
    expect(performance.now() - began).toBeLessThan(5000)
  } finally {
    session.dispose()
  }
}, 110_000)
