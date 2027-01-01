import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { sheet } from '../public.ts'
import { setCellWatch } from './raw-edits.ts'
it('L05 sends the selected watch and removal as registered typed cell edits [cap:SH-46] [cap:CMD-SPREADSHEET-SET-CELL-WATCH]', () => {
  for (const watched of [true, false]) {
    const { edit, ...fields } = setCellWatch('Revenue!B3', watched)
    expect(edit).toBe('setCellWatch')
    const operation = sheet.edits.find((entry) => entry.name === edit)
    expect(operation && Schema.decodeUnknownSync(operation.input)(fields)).toEqual({ cell: 'Revenue!B3', watched })
  }
})
