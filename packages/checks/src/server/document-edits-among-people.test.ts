import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { everyEditOf, type EveryEdit } from './every-edit-among-people.ts'
import {
  besideOthers,
  openPeople,
  sentTwice,
  withoutItsRole,
  withWrongInput,
  type Beside,
  type People,
} from './trying-among-people.ts'

const beside: Beside = {
  fitsBeside: new Set(['addComment', 'replyToComment']),
  fitsBesideTyping: new Set([
    'splitParagraph',
    'insertBlocks',
    'addTable',
    'insertTableRows',
    'addPicture',
    'insertBreak',
    'setHeaderFooter',
    'addFootnote',
    'endnote',
    'addCaption',
    'insertContents',
    'linkTo',
    'addComment',
    'replyToComment',
    'citeSource',
    'setBibliographySource',
    'setSubjectIndex',
    'addChart',
    'copyChart',
  ]),
  fitsWhereItsPlaceWas: new Set(['insertBreak']),
  hasNothingToTypeIn: new Set(['rename', 'moveBlocks', 'resolveComment', 'setAxis', 'setChartStyle']),
  hasNoTarget: new Set([
    'rename',
    'replaceText',
    'populate',
    'setNamedStyle',
    'addTable',
    'addPicture',
    'setSection',
    'setHeaderFooter',
    'setPageNumbers',
    'setFootnote',
    'insertContents',
    'updateContents',
    'reviewChanges',
    'addChart',
    'updateLinks',
    'removeLink',
  ]),
}
describe('every edit of a document, with other people in the file', () => {
  let people: People, every: EveryEdit
  beforeAll(async () => {
    people = await openPeople()
    every = await everyEditOf(people.files, 'document', people.cole)
  }, 900_000)
  afterAll(() => people.files.close())
  it('A05 A06 A07 A09 is tried here, also a new one', () => {
    expect(every.missing).toEqual([])
  })
  it('A05 is refused when somebody else changed, deleted or is typing in what it changes', async () => {
    expect(await besideOthers(people, every)).toEqual({ wrong: [], ...beside })
  }, 1_800_000)
  it('A06 is refused for a person without the role it needs, and changes nothing', async () => {
    expect(await withoutItsRole(people, every)).toEqual([])
  }, 1_800_000)
  it('A07 is done once when the same call comes twice, and refused when the ID was used for something else', async () => {
    expect(await sentTwice(people, every)).toEqual([])
  }, 1_800_000)
  it('A09 is refused when something is missing or wrong in it, with the field and a right example', async () => {
    expect(await withWrongInput(people, every)).toEqual([])
  }, 1_800_000)
})
