import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { componentsBroken, componentsNow } from './components.ts'
import { Saved } from './saved-contract.ts'

it('C01 C09 keeps React Office and useOffice compatible with published consumers [cap:GATE-527]', () => {
  const previous = new URL('../../contract/2026-12-19.json', import.meta.url)
  const { components } = Saved.parse(JSON.parse(readFileSync(previous, 'utf8')))
  expect(componentsBroken(components, componentsNow())).toEqual([])
}, 120_000)
