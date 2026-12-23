import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

const described = new Map(commands().map(({ id, purpose }) => [id, purpose]))
const lengthOf = (id: string): number => described.get(id)?.length ?? Infinity

it('T20 describes the document edit bookmark to agents in at most 120 characters [cap:CMD-DOCUMENT-BOOKMARK]', () => {
  expect(lengthOf('CMD-DOCUMENT-BOOKMARK')).toBeLessThanOrEqual(120)
})
it('T20 describes the document edit control to agents in at most 120 characters [cap:CMD-DOCUMENT-CONTROL]', () => {
  expect(lengthOf('CMD-DOCUMENT-CONTROL')).toBeLessThanOrEqual(120)
})
it('T20 describes the document edit diagram to agents in at most 120 characters [cap:CMD-DOCUMENT-DIAGRAM]', () => {
  expect(lengthOf('CMD-DOCUMENT-DIAGRAM')).toBeLessThanOrEqual(120)
})
it('T20 describes the document edit drawing to agents in at most 120 characters [cap:CMD-DOCUMENT-DRAWING]', () => {
  expect(lengthOf('CMD-DOCUMENT-DRAWING')).toBeLessThanOrEqual(120)
})
it('T20 describes the document edit endnote to agents in at most 120 characters [cap:CMD-DOCUMENT-ENDNOTE]', () => {
  expect(lengthOf('CMD-DOCUMENT-ENDNOTE')).toBeLessThanOrEqual(120)
})
it('T20 describes the document edit equation to agents in at most 120 characters [cap:CMD-DOCUMENT-EQUATION]', () => {
  expect(lengthOf('CMD-DOCUMENT-EQUATION')).toBeLessThanOrEqual(120)
})
