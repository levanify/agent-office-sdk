import { refuse, type Refusal } from '@office/core'
import { child } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { isOn } from '../model/tree.ts'
import { hasOtherProperties } from './core-properties.ts'
import { odtType } from './odt-package.ts'
import { shownDoc } from './shown-doc.ts'
import type { WrittenStory } from './story-parts.ts'
import { writeHtml } from './write-html.ts'
import { writeOdt } from './write-odt.ts'
import { writeRtf } from './write-rtf.ts'
import { StoryReader } from './written-story.ts'

export type ConvertedFormat = 'odt' | 'rtf' | 'html'
export interface Converted {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: ConvertedFormat
  readonly notes: readonly string[]
}
interface Writer {
  readonly type: string
  readonly says: string
  readonly write: (doc: DocReader, story: WrittenStory, note: (text: string) => void) => Uint8Array | undefined
}
const largest = 64_000_000
const writerOf = (format: ConvertedFormat): Writer => {
  switch (format) {
    case 'odt':
      return {
        type: odtType,
        says: 'ODT conversion keeps text, styles, lists, tables, notes and pictures. Layout is approximate.',
        write: writeOdt,
      }
    case 'rtf':
      return {
        type: 'application/rtf',
        says: 'RTF copies keep text, styles, lists, tables, notes and pictures. Layout is approximate.',
        write: (doc, story, note) => writeRtf(doc, story, note, largest),
      }
    case 'html':
      return {
        type: 'text/html',
        says: 'HTML copies keep text, styles, lists, tables, notes and pictures on one page without page layout.',
        write: (doc, story, note) => writeHtml(doc, story, note, largest),
      }
  }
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
    { type, says, write } = writerOf(format),
    { doc: shown } = shownDoc(doc, { comments: false }),
    bytes = write(shown, new StoryReader(shown, note).read(), note)
  if (bytes === undefined) return refuse('too_large', `This document is too large for an ${format.toUpperCase()} copy`)
  if (hasOtherProperties(doc)) note('Only the title was kept from the document properties.')
  note(says)
  return { bytes, type, ending: format, notes: [...notes] }
}
