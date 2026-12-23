import { fileWorkers, type Workshop } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import * as made from './hostile-word97.ts'

const repeats = 'This Word 97–2003 file repeats its parts more often than we read'
const never: readonly (readonly [string, () => Uint8Array, string])[] = [
  ['500 paragraphs with 21,000 settings of one place', () => made.farSettingsForEveryParagraph(500), repeats],
  [
    '10 pictures that swell to 60 MB each',
    () => made.swellingPictures(10, 60),
    'The pictures of this Word 97–2003 file are too large',
  ],
]
const still: readonly (readonly [string, () => Uint8Array])[] = [
  ['5,000 sections that share their settings', () => made.sectionsThatShareSettings(5_000)],
  ['3,000 text boxes', () => made.manyBoxes(3_000)],
  ['one picture in 200 places', () => made.onePictureManyTimes(200, 8)],
  ['fields nested 100,000 deep', () => made.nestedFields(100_000)],
  ['2,000 comments that share their words', () => made.commentsThatShareWords(2_000, 100_000)],
  ['2,000 sections that share their headers', () => made.headersThatShareWords(2_000, 100_000)],
]
describe('DOC files made to break something', () => {
  let workers: Workshop & { readonly close: () => Promise<void> }
  beforeAll(() => {
    workers = fileWorkers(fontFolder, () => undefined, {
      workers: 1,
      secondsToStart: 300,
      seconds: 40,
      megabytes: 1_536,
    })
  })
  afterAll(async () => {
    await workers.close()
  })
  const opens = (bytes: Uint8Array) =>
    workers.run(
      'begin',
      { type: 'document', from: { kind: 'office', name: 'Old.doc', bytes }, now: '2026-12-23T09:00:00.000Z' },
      ['acme'],
    )
  const refuses = async (_what: string, make: () => Uint8Array, message: string): Promise<void> => {
      expect(await opens(make())).toMatchObject({ refused: 'invalid', message })
    },
    reads = async (_what: string, make: () => Uint8Array): Promise<void> => {
      expect(await opens(make())).toHaveProperty('snapshot')
    }
  it.each(never)('F01 P05 refuses a DOC with %s and says why', refuses, 400_000)
  it.each(still)('F01 P05 opens a DOC with %s without repeating the work', reads, 400_000)
  it(
    'F01 P05 refuses a DOC with 3,000 runs that share 21,000 settings and says why [cap:DO-68]',
    () => refuses('runs', () => made.pieceSettingsForEveryRun(3_000), repeats),
    400_000,
  )
  it(
    'F01 P05 opens a DOC with a text box that holds itself 60 times without repeating the work [cap:DO-68]',
    () => reads('boxes', () => made.boxesInsideThemselves(60)),
    400_000,
  )
})
