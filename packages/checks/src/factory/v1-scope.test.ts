import { expect, it } from 'vitest'
import { original } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

it('M04 includes the V1 split and original evidence links in the protected registry', async () => {
  const text = await original(ourRepository, 'v1-baseline.json')
  expect(text).toContain('6fc28da9847abec3a84111da06d1ffd12ecc8c0f')
})
