import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { readOffice } from '@office/deck'
import { fileWorkers, type Workshop } from '@office/server'
import { flatCompound } from '../engines/compound-bytes.ts'
import * as made from './hostile-ppt.ts'
import { oldFile, streamsOf, documentOf } from './ppt-file.ts'
import { fontFolder } from '../access/office-with-real-files.ts'

const saying = (part: string): unknown => expect.stringContaining(part)
const refused = (why: string) => ({ refused: 'invalid', message: saying(why) })
const megabyte = 1024 * 1024
const never: readonly (readonly [string, () => Uint8Array, string])[] = [
  ['groups nested 4,000 deep', () => made.nestedGroups(4_000), 'nested too deeply'],
  ['a record longer than the one around it', made.recordPastParent, 'longer than'],
  ['a history that runs in a circle', made.historyInCircle, 'in a circle'],
  ['a list of parts that 9,000 saves repeat', made.repeatedHistory, 'history is too long'],
  ['one slide listed 9,000 times', () => made.sameSlideOften(9_000), 'overlap'],
  ['9,000 slides in one place', () => made.samePlaceOften(9_000), 'overlap'],
  ['5,000 shapes that repeat one long text', () => made.sameWordsOften(5_000), 'too many shapes and words'],
  ['a text of 6 million empty lines', () => made.onlyReturns(6_000_000), 'too many shapes and words'],
  ['a picture that says it takes 4 GB', () => made.claimedPicture(0xffffffff), 'picture is too large'],
  ['100 pictures that swell to 60 MB each', () => made.swellingPictures(100), 'pictures are too large'],
  ['20,000 streams in the same place', () => made.sharedStreams(20_000), 'used twice'],
  ['folders nested 45,000 deep', () => made.nestedFolders(45_000), 'nested too deeply'],
]
const still: readonly (readonly [string, () => Uint8Array, number, readonly string[]])[] = [
  ['two masters that follow each other', made.mastersInCircle, 100_000, []],
  [
    '50,000 links in one text',
    () => made.manyLinks(50_000),
    10_000_000,
    ['Links to slides, files and programs of this file were left out'],
  ],
  ['a footer of 2 million letters on 500 slides', () => made.longFooters(500), 10_000_000, []],
  ['2,000 places for one picture of 2 MB', () => made.samePictureOften(2_000), 4_000_000, []],
  [
    'a picture that says it takes 60 MB and holds nothing',
    () => made.claimedPicture(60 * megabyte),
    100_000,
    ['A picture could not be read, and was left out'],
  ],
]

const begins = (bytes: Uint8Array) => ({
  type: 'deck' as const,
  from: { kind: 'office' as const, name: 'Old.ppt', bytes },
  now: '2026-12-23T09:00:00.000Z',
})

describe('PPT files made to break something', () => {
  const told: unknown[] = []
  let workers: Workshop & { readonly close: () => Promise<void> }
  const pool = (seconds: number) =>
    fileWorkers(fontFolder, (error) => told.push(error), {
      workers: 1,
      secondsToStart: 300,
      seconds,
      megabytes: 1_536,
    })
  beforeEach(() => {
    workers = pool(10)
  })
  afterEach(async () => {
    await workers.close()
  })
  const opens = (bytes: Uint8Array) => workers.run('begin', begins(bytes), ['acme'])
  it.each(never)(
    'V11 refuses %s soon and says why [cap:SL-55]',
    async (_name, file, why) => {
      expect(await opens(file())).toMatchObject(refused(why))
      expect(told).toEqual([])
    },
    330_000,
  )
  it.each(still)(
    'V11 opens %s without growing [cap:SL-55]',
    async (_name, file, most, said) => {
      const bytes = file(),
        server = pool(60),
        before = process.cpuUsage()
      try {
        expect(readOffice(bytes, 'Old.ppt')).not.toHaveProperty('refused')
        const { user, system } = process.cpuUsage(before)
        expect((user + system) / 1_000_000).toBeLessThan(10)
        const arrived = await server.run('begin', begins(bytes), ['acme'])
        expect(arrived).not.toHaveProperty('refused')
        if ('refused' in arrived) return
        expect(arrived.snapshot.length).toBeLessThan(most)
        expect(arrived.notes.slice(1)).toEqual(said)
        expect(told).toEqual([])
      } finally {
        await server.close()
      }
    },
    330_000,
  )
  it('F01 opens a PPT file of 1,000 slides with notes within the limits of a server [cap:SL-55]', async () => {
    const server = fileWorkers(fontFolder, (error) => told.push(error), { workers: 1, secondsToStart: 300 })
    try {
      const arrived = await server.run('begin', begins(made.manySlides(1_000)), ['acme'])
      expect(arrived).not.toHaveProperty('refused')
      expect(told).toEqual([])
    } finally {
      await server.close()
    }
  }, 400_000)
  it('V11 refuses a PPT file that ends at any stream or any record [cap:SL-55]', async () => {
    const streams = streamsOf([documentOf([])]),
      whole = oldFile({ slides: [{ boxes: [], notes: 'Said' }] })
    expect(await opens(flatCompound(streams))).not.toHaveProperty('refused')
    const cut = (name: string, to: number) =>
      flatCompound(new Map([...streams].map(([one, bytes]) => [one, one === name ? bytes.slice(0, to) : bytes])))
    for (const [name, bytes] of streams)
      for (let to = 0; to < bytes.length; to += 4)
        if (name !== 'Current User' || to < 20) expect(await opens(cut(name, to))).toMatchObject({ refused: 'invalid' })
    for (let to = 0; to < whole.length; to += 512)
      expect(await opens(whole.slice(0, to))).toMatchObject({ refused: 'invalid' })
    expect(told).toEqual([])
  }, 330_000)
})
