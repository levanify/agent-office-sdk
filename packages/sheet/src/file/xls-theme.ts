import { BrokenXml, NotAnOfficeFile, OfficePackage, readXml } from '@office/ooxml'
import type { Theme } from '../model/workbook.ts'
import { blankTheme } from './blank-theme.ts'
import { olderColours } from './number-formats.data.ts'
import { readTheme } from './theme.ts'
import { joinXls } from './xls-binary.ts'

export interface LegacyTheme {
  readonly xml: string
  readonly theme: Theme
}
const usual = (): LegacyTheme => {
  const xml = blankTheme(olderColours, 'Cambria')
  return { xml, theme: readTheme(readXml(xml)) }
}
export function legacyTheme(parts: readonly Uint8Array[]): LegacyTheme {
  const whole = joinXls(parts).subarray(4)
  if (whole.length === 0) return usual()
  try {
    const own = OfficePackage.open(whole),
      path = own.paths.find((one) => /theme\d*\.xml$/i.test(one)),
      xml = path === undefined ? undefined : own.text(path)
    if (xml === undefined) return usual()
    return { xml, theme: readTheme(readXml(xml)) }
  } catch (problem) {
    if (problem instanceof BrokenXml || problem instanceof NotAnOfficeFile) return usual()
    throw problem
  }
}
