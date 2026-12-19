import { isRefusal } from '@office/core'
import { doc, readOffice, writeDocument } from '@office/doc'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { startOf, startsOfOne, startsOfTwo, startsWithContents } from '../documents/chain-starts.ts'
import { runChain } from '../documents/run-chain.ts'
import { runEarlierUndone, runTwoAuthors, type Kind } from '../documents/two-author-chains.ts'
import type { LongRun, Opened } from './frame.ts'
import { OfficeFiles } from './office-files.ts'

const one = (startsFor: () => readonly Uint8Array[]) => (): Opened => { const starts = startsFor(); return { play: (turns, { seed, length }) => { const { wrong, steps, refused } = runChain(turns, length, startOf(starts, seed)); return { wrong, counts: { done: steps, refused: refused.length } } } } }
const two = (kind: Kind, startsFor = startsOfTwo) => (): Opened => { const starts = startsFor(); return { play: (turns, { seed, length }) => { const { wrong, ...counts } = runTwoAuthors(turns, length, startOf(starts, seed), kind); return { wrong, counts } } } }
const earlier = (kind: Kind, startsFor = startsOfTwo) => (): Opened => { const starts = startsFor(); return { play: (turns, { seed, length }) => { const { wrong, ...counts } = runEarlierUndone(turns, length, startOf(starts, seed), kind); return { wrong, counts } } } }
const office = (): Opened => {
  const files = new OfficeFiles('docx', (bytes, title) => { const arrived = readOffice(bytes, title); if (isRefusal(arrived)) return undefined; return { start: arrived.snapshot, known: new Set([...arrived.notes, ...checkPackage(OfficePackage.open(writeDocument(doc.open(arrived.snapshot), { copy: 'full' }).bytes)).map((f) => JSON.stringify(f))]) } })
  return { play: (turns, { seed, length }) => {
    const { name, opened: { start, known } } = files.for(seed)
    turns.say(name)
    const { wrong, steps, refused } = runChain(turns, length, start, undefined, known)
    return { wrong, counts: { done: steps, refused: refused.length } }
  } }
}
export const docRuns = {
  'doc-one': { proves: 'W01', says: 'Chains of document edits. Each step is saved, checked, undone, redone and done on another copy', length: 15, opens: one(startsOfOne) },
  'doc-two': { proves: 'E02', says: 'Two authors change one document, in both orders', length: 8, opens: two('usual') },
  'doc-two-across': { proves: 'E02', says: 'The same with moves between body, headers and footnotes, references to references and styles on styles', length: 8, opens: two('across parts') },
  'doc-two-files': { proves: 'E02', says: 'The same, also saved as a file and opened again between the steps', length: 8, opens: two('through files') },
  'doc-earlier': { proves: 'E08', says: 'An earlier change to a document is taken back after later ones', length: 8, opens: earlier('usual') },
  'doc-earlier-across': { proves: 'E08', says: 'The same with moves between the parts of a document', length: 8, opens: earlier('across parts') },
  'doc-one-contents': { proves: 'W01', says: 'One author on a document with a table of contents, which follows its headings', length: 15, opens: one(startsWithContents) },
  'doc-two-contents': { proves: 'E02', says: 'Two authors on a document with a table of contents', length: 8, opens: two('usual', startsWithContents) },
  'doc-earlier-contents': { proves: 'E08', says: 'An earlier change is taken back in a document with a table of contents', length: 8, opens: earlier('usual', startsWithContents) },
  'doc-office': { proves: 'W01', says: 'The chains of one author on public documents that Word made', length: 12, opens: office },
} as const satisfies Readonly<Record<string, LongRun>>
