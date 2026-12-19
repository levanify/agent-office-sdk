import { expect, it } from 'vitest'
import { linksAgain } from '../changing/cited-later.ts'
import { plainMessage } from './plain-message.ts'

it('E12 a message for people leaves out what only a program can do', () => {
  expect(plainMessage('A12 is locked. Somebody who knows the password can take the protection off with protectSheet')).toBe('A12 is locked. Somebody who knows the password can take the protection off')
  expect(plainMessage('This writes over 12 cells. Add "overwrite": true if you mean it.')).toBe('This writes over 12 cells.')
  expect(plainMessage('Model!A1 has no result. The right form is like {"edit":"addTable","name":"a. b"}')).toBe('Model!A1 has no result.')
  expect(plainMessage('A sheet called Sales with numbers is there already')).toBe('A sheet called Sales with numbers is there already')
  expect(plainMessage('The sheet with iPhone sales is protected')).toBe('The sheet with iPhone sales is protected')
})
it('E12 a question about linked numbers has no words for a program, whatever way the engine says it', () => {
  expect(plainMessage(linksAgain)).toBe('This would remove a linked number.')
  expect(plainMessage('This would remove a linked number. Send "linksMayGo": true if the link may go')).toBe('This would remove a linked number.')
  expect(plainMessage('Revenue!C12 may be old. Calculate it first, or send "oldIsFine": true to link it as it is. Nothing was changed')).toBe('Revenue!C12 may be old. Nothing was changed')
})
