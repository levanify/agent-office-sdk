import { child } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import type { Comparison } from './comparison.ts'
import { saidBy } from './properties.ts'

const told: readonly (readonly [string, string])[] = [['w:documentProtection', 'the limits on editing'], ['w:trackRevisions', 'whether Word tracks changes'], ['w:mirrorMargins', 'the mirrored margins']]
const settingIn = (doc: DocReader, name: string): string => { const path = doc.related('settings'); return path === undefined ? '' : saidBy(child(doc.tree(path), name)) }
const hyphenates = (doc: DocReader): boolean => settingIn(doc, 'w:autoHyphenation') !== '' && doc.formatting.sheet.defaults.paragraph.noHyphens !== true
export function settingNotes({ gave, came, say }: Comparison): void {
  for (const [name, what] of told) if (settingIn(gave, name) !== settingIn(came, name)) say(`A setting of the document was changed in Office: ${what}. That was not taken over`)
  if (hyphenates(gave) !== hyphenates(came)) say('A setting of the document was changed in Office: the hyphenation. That was not taken over')
}
