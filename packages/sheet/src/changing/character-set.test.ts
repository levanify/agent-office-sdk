import { expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, shown } from './on-the-rich-workbook.ts'

it('N05 a workbook can use Mac Roman for CHAR and CODE without changing another file or losing undo', () => {
  const file = openSheet(calculated()), addresses = 'Revenue!B40 Revenue!C40 Revenue!D40 Revenue!E40'
  done(file.request([{ edit: 'setCells', at: 'Revenue!B40', values: [['=CHAR(128)', '=CODE("Äpfel")', '=CODE("✓")', '=CODE(B40)']] }], contextOf(), atNine))
  const copy = openSheet(file.save()), windows = ['€', 196, 63, 128], mac = ['Ä', 128, 95, 128]
  expect(shown(file, addresses)).toEqual(windows)
  const change = done(file.request([{ edit: 'setCalculation', characterSet: 'mac-roman' }], contextOf('u_1', 'm'), atNine))
  expect(shown(file, addresses)).toEqual(mac)
  expect(shown(openSheet(file.save()), addresses)).toEqual(mac)
  expect(shown(copy, addresses)).toEqual(windows)
  copy.replay(change)
  expect(shown(copy, addresses)).toEqual(mac)
  done(file.accept(change.undo, atNine, {}, 'undo'))
  expect(shown(file, addresses)).toEqual(windows)
})
