import { expect, it } from 'vitest'
import { z } from 'zod'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { commands, drift } from '../../factory/expanded/commands.ts'
import { ourRepository } from './small-repository.ts'

it('C02 M04 retains original Office contracts separately from the additive Board revision', async () => {
  const old = z
    .array(specification)
    .parse(JSON.parse(await original(ourRepository, 'specifications.json')))
    .filter((row) => row.family === 'Lifecycle')
  const actual = commands().filter((row) => row.family === 'Lifecycle')
  const changes = drift(actual, old)
  expect(changes.map((message) => message.split(' ')[0]).sort()).toEqual([
    'ACTION-CREATE',
    'ACTION-EDIT',
    'ACTION-FETCH',
    'ACTION-MERGE',
    'ACTION-RESTORE',
    'ACTION-SEARCH',
    'ACTION-UNDO',
  ])
  const revisions = await original(ourRepository, 'action-revisions.json')
  expect(revisions).toContain('ACTION-FETCH')
})
