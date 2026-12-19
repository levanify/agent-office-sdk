import type { RawEdit } from '@office/core'
import { deck, openSnapshot as openDeck, saveSnapshot as saveDeck, writeDeck, type Deck, type DeckReader } from '@office/deck'
import { doc, writeDocument, type Doc, type DocReader } from '@office/doc'
import type { HasMargin } from '@office/draw'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { sheet, type Workbook, type WorkbookReader } from '@office/sheet'
import { markedDeck, wrongIn } from '../decks/chain-rules.ts'
import { Dice, nextEdit } from '../decks/random-edits.ts'
import { TryDeck } from '../decks/try-deck.ts'
import { RandomEdits } from '../documents/random-edits.ts'
import { sampleDocument } from '../documents/sample-document.ts'
import { FolderPeople } from '../server/folder-chains.ts'
import { LinkedNumberChains } from '../server/linked-number-chains.ts'
import { EveryFault, type SmallStory } from '../server/every-fault.ts'
import { runFiveBrowsers } from '../server/five-browsers.ts'
import { Servers, type Played } from '../server/live-file.ts'
import { MergeStops } from '../server/merge-stops.ts'
import { stateText } from '../../../sheet/src/changing/state-text.ts'
import { structured, structureEdit } from '../../../sheet/src/changing/structure-edits.ts'
import { faultsIn, written } from '../../../sheet/src/file/made-file.ts'
import type { LongRun, Opened } from './frame.ts'

const atOnce = 8, textOf = (bytes: Uint8Array): string => Buffer.from(bytes).toString('latin1')
const writes = (row: number, value: string): RawEdit => ({ edit: 'setCells', at: `'Jan'!K${row}`, values: [[value]] })
export const smallStory: SmallStory = {
  together: [[writes(31, 'ann-one'), writes(32, 'ben-one')], [writes(33, 'ann-two'), writes(34, 'ben-two')]], byServer: writes(35, 'server-one'), last: writes(36, 'ben-last'),
  shows: (text) => ['ann-one', 'ben-one', 'ben-two', 'server-one', 'ben-last'].every((word) => text.includes(word)) && !text.includes('ann-two'),
}
export const sheets = (): Played<WorkbookReader, Workbook> => ({
  kind: 'spreadsheet', type: sheet, file: { name: 'Live.xlsx', bytes: written(structured().reader).bytes }, says: (book) => stateText(book, 'trusted'), faults: (bytes) => faultsIn(written(sheet.open(bytes)).bytes),
  next: (turns, book) => structureEdit((most) => Math.floor(turns.next() * most), book),
})
export const decks = (): Played<DeckReader, Deck> => ({
  kind: 'deck', type: deck, file: { name: 'Live.pptx', bytes: writeDeck(openDeck(markedDeck())).bytes }, says: (file) => textOf(saveDeck(file)), faults: (bytes) => wrongIn(openDeck(bytes)),
  next: (turns, file) => nextEdit(new TryDeck(saveDeck(file)), new Dice(turns.next)),
})
export const documents = (): Played<DocReader, Doc> => ({
  kind: 'document', type: doc, file: { name: 'Live.docx', bytes: writeDocument(doc.open(sampleDocument())).bytes }, says: (file) => textOf(doc.save(file)), faults: (bytes) => checkPackage(OfficePackage.open(writeDocument(doc.open(bytes)).bytes)).map((f) => JSON.stringify(f)),
  next: (turns, file) => new RandomEdits(turns.next).step(file),
})
const five = <Reader extends HasMargin, Writer extends Reader>(make: () => Played<Reader, Writer>) => async (): Promise<Opened> => {
  const servers = await Servers.start(), played = make()
  return { play: (turns, { length }) => runFiveBrowsers(servers, turns, length, played), close: () => servers.close() }
}
const everyFault = async (): Promise<Opened> => {
  const servers = await Servers.start(), every = await EveryFault.count(servers, sheets(), smallStory)
  return {
    play: async ({ seed }) => {
      const first = ((seed - 1) * atOnce) % every.cases.length, some = every.cases.slice(first, first + atOnce), wrong = (await Promise.all(some.map((one) => every.play(one)))).filter((found) => found !== undefined)
      return { wrong: some.length === 0 ? 'No message was sent' : wrong.length === 0 ? undefined : wrong.join('\n'), counts: { cases: some.length, of: seed === 1 ? every.cases.length : 0 } }
    },
    close: () => servers.close(),
  }
}
const folders = async (): Promise<Opened> => { const all = await FolderPeople.start(); return { play: (turns, { length }) => all.run(turns, length), close: () => all.close() } }
const stopped = async (): Promise<Opened> => { const all = await MergeStops.start(); return { play: (turns, { length }) => all.run(turns, length), close: () => all.close() } }
const linked = async (): Promise<Opened> => { const all = await LinkedNumberChains.start(); return { play: (turns, { length }) => all.run(turns, length), close: () => all.close() } }
const says = (what: string): string => `Five browsers with the real connection change one ${what} through two real servers, with lost and doubled messages, lost lines, undo, changes by the server and a new owning server. In the end all have the same file, and each change is saved once or said to be lost`
export const serverRuns = {
  'server-sheet': { proves: 'E01', says: says('workbook'), length: 60, opens: five(sheets) },
  'server-deck': { proves: 'E01', says: says('deck'), length: 60, opens: five(decks) },
  'server-doc': { proves: 'E01', says: says('document'), length: 60, opens: five(documents) },
  'server-every-fault': { proves: 'E01', says: 'Two browsers play one small story of six changes and one undo. Eight files in a chain, and in each one message is lost, sent twice or cut off, or another server takes the file at that moment. Every change is there once in the end', length: 1, opens: everyFault },
  'server-folders': { proves: 'G02', says: 'Five people make, move, rename, remove and undo folders at the same moment. Each step is compared with the accepted changes done one after another, no folder is inside itself, and no file is lost', length: 40, opens: folders },
  'server-merges': { proves: 'E09', says: 'A draft over a model and a deck is merged while the server stops after any message to its database, and somebody else changes one of the files before and after. All of it goes in or nothing, and the same call again finishes it', length: 4, opens: stopped },
  'server-links': { proves: 'L02', says: 'Twenty linked numbers of one model stand in a deck, a document and a second model. Two people and an agent type, sort, fill, cut, insert, delete, undo, restore and merge in the model. After each step every number shown is one that stood beside its own label, is called current only when it still does, and is missing only when it is called gone', length: 40, opens: linked },
} as const satisfies Readonly<Record<string, LongRun>>
