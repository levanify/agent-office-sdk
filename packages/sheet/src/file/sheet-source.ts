import { childrenOf, elementsOf, type Element } from '@office/ooxml'
import type { Sheet, Theme } from '../model/workbook.ts'
import type { FormulaReader } from './read-formulas.ts'
import type { RuleLook } from './read-styles.ts'
import { slicesNamed, treeOf, type Sliced } from './xml-slices.ts'

export const extensions = {
  manualRows: 'urn:agent-office:spreadsheet:manual-rows',
  formatRules: '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
  inputRules: '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}',
  sparklines: '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}',
} as const
export interface SheetSource {
  readonly sheet: Sheet
  readonly number: number
  readonly formulas: FormulaReader
  readonly ruleStyles: readonly RuleLook[]
  readonly theme: Theme
  readonly one: (name: string) => Element | undefined
  readonly all: (name: string) => readonly Element[]
  readonly extension: (uri: string) => Element | undefined
}
export function sheetSource(
  sliced: Sliced,
  about: Pick<SheetSource, 'sheet' | 'number' | 'formulas' | 'ruleStyles' | 'theme'>,
): SheetSource {
  const trees = new Map<string, readonly Element[]>()
  const all = (name: string): readonly Element[] => {
    const known = trees.get(name) ?? slicesNamed(sliced, name).map(treeOf)
    trees.set(name, known)
    return known
  }
  return { ...about, all, one: (name) => all(name)[0], extension: (uri) => extensionIn(all('extLst')[0], uri) }
}
export function extensionIn(list: Element | undefined, uri: string): Element | undefined {
  const ext = childrenOf(list, 'ext').find((e) => (e.attributes['uri'] ?? '').toLowerCase() === uri.toLowerCase())
  return ext === undefined ? undefined : elementsOf(ext)[0]
}
export const given = <Name extends string, T>(name: Name, value: T | undefined): { readonly [K in Name]?: T } => {
  const none: { readonly [K in Name]?: T } = {}
  return value === undefined ? none : { ...none, [name]: value }
}
