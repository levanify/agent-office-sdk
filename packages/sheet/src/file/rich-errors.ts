import { at, attribute, childrenOf, numberAt, textOf, type Element } from '@office/ooxml'
import type { ErrorValue } from '../model/cell.ts'
import type { OpenedFile } from './opened-file.ts'

export function richErrors(file: OpenedFile, metadata: Element | undefined): ReadonlyMap<number, ErrorValue> {
  const errors = new Map<number, ErrorValue>()
  const kind = childrenOf(at(metadata, 'metadataTypes'), 'metadataType').findIndex((type) => attribute(type, 'name') === 'XLRICHVALUE')
  if (kind < 0) return errors
  const structures = file.one(file.workbook, 'rdRichValueStructure'), values = file.one(file.workbook, 'rdRichValue')
  if (structures === undefined || values === undefined) return errors
  const positions = childrenOf(file.tree(structures), 'xlrd:s').map((s) => attribute(s, 't') === '_error' ? childrenOf(s, 'xlrd:k').findIndex((key) => attribute(key, 'n') === 'errorType') : -1)
  const codes = childrenOf(file.tree(values), 'xlrd:rv').map((value) => {
    const index = positions[numberAt(value, 's') ?? -1]
    return index === undefined || index < 0 ? '' : textOf(childrenOf(value, 'xlrd:v')[index])
  })
  const rich = childrenOf(metadata, 'futureMetadata').find((part) => attribute(part, 'name') === 'XLRICHVALUE')
  const entries = childrenOf(rich, 'bk').map((entry) => codes[numberAt(at(entry, 'extLst', 'ext', 'xlrd:rvb'), 'i') ?? -1])
  for (const [i, block] of childrenOf(at(metadata, 'valueMetadata'), 'bk').entries()) {
    const record = childrenOf(block, 'rc').find((rc) => numberAt(rc, 't') === kind + 1)
    const code = entries[numberAt(record, 'v') ?? -1]
    if (code === '13' || code === '8') errors.set(i + 1, { error: code === '13' ? '#CALC!' : '#SPILL!' })
  }
  return errors
}
