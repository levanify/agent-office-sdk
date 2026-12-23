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
  const found = new Map<number, Biff>()
  for (const { type, body } of records(data, start, 16)) {
    if (type === 0x200) break
    if (type === 0xd || type === 0xc || type === 0x11 || type === 0x10) found.set(type, body)
  }
  const mode = found.get(0xd)?.word(0) ?? modes.auto,
    loopCount = found.get(0xc)?.word(0) ?? 100,
    loopChange = found.get(0x10)?.number(0) ?? 0.001
  if (loopCount < 1 || loopCount > 32767 || loopChange < 0) badXls('Invalid calculation settings.')
  return {
    mode: mode === modes.manual ? 'manual' : mode === modes.autoNoTable ? 'autoNoTable' : 'auto',
    loops: (found.get(0x11)?.word(0) ?? 0) !== 0,
    loopCount,
    loopChange,
  }
}
