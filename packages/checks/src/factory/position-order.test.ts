import { expect, it } from 'vitest'
import { commands } from '../../factory/expanded/commands.ts'

it('D08 keeps published position refusals in order while exposing invalid connector requests [cap:CMD-DECK-SET-POSITION]', () => {
  const position = commands().find((command) => command.id === 'CMD-DECK-SET-POSITION')
  expect(position?.outputs).toBe(
    'Change only resolved deck targets. Compare the stored revision and undo. Check refusals deleted, not_allowed, unsupported, invalid',
  )
})
