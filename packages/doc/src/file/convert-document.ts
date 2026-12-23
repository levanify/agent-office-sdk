import { refuse, type Refusal } from '@office/core'
import { child } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { isOn } from '../model/tree.ts'
import { odtType } from './odt-package.ts'
import { shownDoc } from './shown-doc.ts'
import { writeOdt } from './write-odt.ts'
import { StoryReader } from './written-story.ts'

export type ConvertedFormat = 'odt'
export interface Converted {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: ConvertedFormat
  readonly notes: readonly string[]
}
function isRestricted(doc: DocReader): boolean {
  const path = doc.related('settings'),
    protection = path === undefined ? undefined : child(doc.tree(path), 'w:documentProtection'),
    enforced = protection?.attributes['w:enforcement']
  return enforced !== undefined && isOn(enforced)
}
export function convertDocument(doc: DocReader, format: ConvertedFormat): Converted | Refusal {
  if (isRestricted(doc))
    return refuse('unsupported', 'This document restricts editing, and the copy would drop that restriction')
  const notes = new Set<string>(),
    note = (text: string): void => {
      notes.add(text)
    },
    { doc: shown } = shownDoc(doc, { comments: false }),
    bytes = writeOdt(shown, new StoryReader(shown, note).read(), note)
  if (bytes === undefined) return refuse('too_large', 'This document is too large for an ODT copy')
  note('ODT conversion keeps text, styles, lists, tables, notes and pictures. Layout is approximate.')
  return { bytes, type: odtType, ending: format, notes: [...notes] }
}
