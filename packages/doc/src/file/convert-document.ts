import { refuse, type Refusal } from '@office/core'
import { child, OfficePackage } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { isOn } from '../model/tree.ts'
import { onceEdited } from '../model/unmarked-changes.ts'
import { hasOtherProperties } from './core-properties.ts'
import { toOldWord } from '../word97/writing/to-old-word.ts'
import { odtType } from './odt-package.ts'
import { notCurrent, type NotCurrent } from './office-file.ts'
import { pagesNote } from './refresh-marks.ts'
import { numbersIn } from './page-numbers.ts'
import { shownDoc } from './shown-doc.ts'
import type { WrittenStory } from './story-parts.ts'
import { writeDocument, type WriteChoice } from './write-document.ts'
import { writeHtml } from './write-html.ts'
import { writeOdt } from './write-odt.ts'
import { writeRtf } from './write-rtf.ts'
import { StoryReader } from './written-story.ts'

type StoryFormat = 'odt' | 'rtf' | 'html'
export type ConvertedFormat = StoryFormat | 'doc'
export interface Converted {
  readonly bytes: Uint8Array
  readonly type: string
  readonly ending: ConvertedFormat
  readonly notes: readonly string[]
  readonly onceEdited?: readonly string[]
  readonly notCurrent: readonly NotCurrent[]
}
interface Writer {
  readonly type: string
  readonly says: string
  readonly write: (doc: DocReader, story: WrittenStory, note: (text: string) => void) => Uint8Array | undefined
}
const largest = 64_000_000
const writerOf = (format: StoryFormat): Writer => {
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
const tooLarge = (format: ConvertedFormat): Refusal =>
  refuse('too_large', `This document is too large for ${format === 'doc' ? 'a' : 'an'} ${format.toUpperCase()} copy`)
function word97Copy(doc: DocReader, choice: WriteChoice): Converted | Refusal {
  const written = writeDocument(doc, choice),
    { bytes, notes } = toOldWord(OfficePackage.open(written.bytes))
  if (bytes.length > largest) return tooLarge('doc')
  return {
    bytes,
    type: 'application/msword',
    ending: 'doc',
    notes: [
      'DOC copies keep text, styles, lists, tables, notes and pictures. Layout is approximate.',
      ...(written.unknownPages ? [pagesNote] : []),
      ...notes,
    ],
    ...onceEdited(doc),
    notCurrent: notCurrent(choice.copy === 'full' ? doc : shownDoc(doc, { comments: false }).doc),
  }
}
export function convertDocument(
  doc: DocReader,
  format: ConvertedFormat,
  choice: WriteChoice = { copy: 'full' },
): Converted | Refusal {
  if (isRestricted(doc))
    return refuse('unsupported', 'This document restricts editing, and the copy would drop that restriction')
  if (format === 'doc') return word97Copy(doc, choice)
  const notes = new Set<string>(),
    note = (text: string): void => {
      notes.add(text)
    },
    { type, says, write } = writerOf(format),
    { doc: shown } = shownDoc(doc, { comments: false }),
    bytes = write(shown, new StoryReader(shown, note, numbersIn(shown, choice)).read(), note)
  if (bytes === undefined) return tooLarge(format)
  if (hasOtherProperties(doc)) note('Only the title was kept from the document properties.')
  if (choice.copy === 'full' && doc.margin.comments.length > 0) note('Comments are left out')
  note(says)
  return { bytes, type, ending: format, notes: [...notes], notCurrent: notCurrent(shown) }
}
