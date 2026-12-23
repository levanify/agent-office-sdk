import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

const described = new Map(commands().map(({ id, purpose }) => [id, purpose]))
const lengthOf = (id: string): number => described.get(id)?.length ?? Infinity

it('T20 describes the document edit addChart to agents in at most 170 characters [cap:CMD-DOCUMENT-ADD-CHART]', () => {
  expect(lengthOf('CMD-DOCUMENT-ADD-CHART')).toBeLessThanOrEqual(170)
})
it('T20 describes the document edit addPicture to agents in at most 95 characters [cap:CMD-DOCUMENT-ADD-PICTURE]', () => {
  expect(lengthOf('CMD-DOCUMENT-ADD-PICTURE')).toBeLessThanOrEqual(95)
})
