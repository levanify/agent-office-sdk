import { serve } from '@office/server'
import { expect, it } from 'vitest'
import { notesType } from '../server/notes-served.ts'
it('U01 refuses XLSB registration on a text provider before it opens a file [cap:SH-78]', () => {
  expect(serve(notesType).endings).toEqual(['txt'])
  const { readOffice, writeOffice } = notesType
  if (readOffice === undefined) throw new Error('Expected the Office-enabled notes fixture')
  expect(() => serve({ ...notesType, readOffice, writeOffice, endings: ['txt', 'xlsb'] })).toThrow(TypeError)
})
