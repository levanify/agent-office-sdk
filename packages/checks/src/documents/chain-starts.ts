import { doc } from '@office/doc'
import { sampleDocument } from './sample-document.ts'
import { markedDocument } from './still-true.ts'
import { trackedDocument } from './tracked-document.ts'
import { startWith } from './two-authors.ts'

export const startsOfOne = (): readonly Uint8Array[] => [sampleDocument(), trackedDocument(), doc.empty('Empty'), markedDocument()]
export const startsOfTwo = (): readonly Uint8Array[] => [sampleDocument(), trackedDocument(), doc.empty('Empty')]
const heading = (paragraph: string, level: number) => ({ paragraph, named: `Heading ${level}` })
export const startsWithContents = (): readonly Uint8Array[] => [startWith([
  { edit: 'insertBlocks', where: 'start', blocks: [heading('Results', 1), { paragraph: 'Net debt fell.' }, heading('Retail', 2), heading('Wholesale', 2), heading('Outlook', 1), { paragraph: 'Nothing changes.' }] },
  { edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 5'], list: { numbers: '1.' } }, { edit: 'insertContents', where: 'start' },
])]
export function startOf(starts: readonly Uint8Array[], seed: number): Uint8Array {
  const start = starts[seed % starts.length]
  if (start === undefined) throw new Error(`There is no document for chain ${seed}`)
  return start
}
