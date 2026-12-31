import { Schema } from 'effect'
import { at, attribute, childrenOf, numberAt, textOf, type Element } from '@office/ooxml'
import { UserText } from '@office/core'
import type { Typed } from '../model/cell.ts'
import { cellMedia } from './cell-media.ts'
import { readEscaped } from './escaped-text.ts'
import type { OpenedFile } from './opened-file.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

const slotField = '_rvRel:LocalImageIdentifier'
export function richCells(file: OpenedFile, metadata: Element | undefined): ReadonlyMap<number, Typed> {
  const found = new Map<number, Typed>()
  const indices = richIndices(metadata)
  if (indices.size === 0) return found
  const structures = file.one(file.workbook, 'rdRichValueStructure'),
    values = file.one(file.workbook, 'rdRichValue')
  if (structures === undefined || values === undefined) return found
  const media = cellMedia(file)
  const forms = childrenOf(file.tree(structures), 'xlrd:s').map((s) => ({
    kind: attribute(s, 't'),
    fields: childrenOf(s, 'xlrd:k').map((key) => attribute(key, 'n')),
  }))
  const contents = childrenOf(file.tree(values), 'xlrd:rv').map((value): Typed | undefined => {
    const form = forms[numberAt(value, 's') ?? -1],
      texts = childrenOf(value, 'xlrd:v').map(textOf),
      said = (field: string) => texts[form?.fields.indexOf(field) ?? -1]
    if (form?.kind === '_error')
      return said('errorType') === '13'
        ? { error: '#CALC!' }
        : said('errorType') === '8'
          ? { error: '#SPILL!' }
          : undefined
    const part = form?.kind === '_localImage' ? media[Number(said(slotField) ?? -1)] : undefined
    return part === undefined
      ? undefined
      : {
          error: '#VALUE!',
          picture: {
            part: readUserText(part),
            about: readUserText(readEscaped(said('Text') ?? '')),
          },
        }
  })
  for (const [mark, index] of indices) {
    const content = contents[index]
    if (content !== undefined) found.set(mark, content)
  }
  return found
}

export function richIndices(metadata: Element | undefined): ReadonlyMap<number, number> {
  const indices = new Map<number, number>()
  const kind = childrenOf(at(metadata, 'metadataTypes'), 'metadataType').findIndex(
    (type) => attribute(type, 'name') === 'XLRICHVALUE',
  )
  if (kind < 0) return indices
  const rich = childrenOf(metadata, 'futureMetadata').find((part) => attribute(part, 'name') === 'XLRICHVALUE')
  const entries = childrenOf(rich, 'bk').map((entry) => numberAt(at(entry, 'extLst', 'ext', 'xlrd:rvb'), 'i'))
  for (const [i, block] of childrenOf(at(metadata, 'valueMetadata'), 'bk').entries()) {
    const record = childrenOf(block, 'rc').find((rc) => numberAt(rc, 't') === kind + 1)
    const index = entries[numberAt(record, 'v') ?? -1]
    if (index !== undefined) indices.set(i + 1, index)
  }
  return indices
}
