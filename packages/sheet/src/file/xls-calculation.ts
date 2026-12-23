import type { Calculation } from '../model/workbook.ts'
import { numberBytes, record, words } from './xls-binary.ts'
import { badXls } from './xls-container.ts'
import { records, type Biff } from './xls-records.ts'

const modes = { manual: 0, auto: 1, autoNoTable: 0xffff } as const
export const calculationRecords = ({ mode, loops, loopCount, loopChange }: Calculation): readonly Uint8Array[] => [
  record(0xd, words(modes[mode])),
  record(0xc, words(loopCount)),
  record(0xf, words(1)),
  record(0x11, words(Number(loops))),
  record(0x10, numberBytes(loopChange)),
  record(0x5f, words(1)),
]
export function xlsCalculation(data: Biff, start: number) {
  const found: { mode?: Calculation['mode']; loops?: boolean; loopCount?: number; loopChange?: number } = {}
  for (const { type, body } of records(data, start, 16)) {
    if (type === 0xd) {
      const mode = body.word(0)
      found.mode = mode === modes.manual ? 'manual' : mode === modes.autoNoTable ? 'autoNoTable' : 'auto'
    } else if (type === 0xc) found.loopCount = body.word(0)
    else if (type === 0x11) found.loops = body.word(0) !== 0
    else if (type === 0x10) found.loopChange = body.number(0)
    else if (type === 0x200) break
  }
  if ((found.loopCount ?? 1) < 1 || (found.loopCount ?? 1) > 32767 || (found.loopChange ?? 0) < 0)
    badXls('Invalid calculation settings.')
  return found
}
