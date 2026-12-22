import { expect, it } from 'vitest'
import { scopeAt } from '../../factory/expanded/catalog.ts'
import { commands } from '../../factory/expanded/commands.ts'
import { ourRepository } from './small-repository.ts'

it('C02 M04 keeps the typed checklist reply and subsequent artifact schemas registered in order [cap:WORK-G1]', async () => {
  const available = await scopeAt(ourRepository).catch((error: unknown) => {
    if (error instanceof Error && error.message.includes('changed contract')) return error.message
    throw error
  })
  expect(typeof available).toBe('object')
  if (typeof available === 'string') throw Error(available)
  const schema = available.find((row) => row.id === 'ACTION-FETCH')
  const live = commands().find((row) => row.id === 'ACTION-FETCH')
  expect(schema).toMatchObject({ family: 'Lifecycle', operation: 'fetch', route: 'fetch' })
  expect(schema?.outputs).toBe(live?.outputs)
  expect(schema?.inputs).toBe(live?.inputs)
  expect(schema?.parents).toContain('WORK-K1')
})
