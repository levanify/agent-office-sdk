import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

it('D08 keeps the published position refusals as they were first registered [cap:CMD-DECK-SET-POSITION]', () => {
  const position = commands().find((command) => command.id === 'CMD-DECK-SET-POSITION')
  expect(position?.outputs).toBe(
    'Change only resolved deck targets. Compare the stored revision and undo. Check refusals deleted, not_allowed, unsupported',
  )
})
