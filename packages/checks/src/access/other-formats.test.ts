import { Buffer } from 'node:buffer'
import { atLeast, isRefusal, type Role } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { compoundParts } from '../engines/compound-bytes.ts'
import { unlockedFile } from '../engines/office-lock.ts'
import { password, takesLocked } from '../server/locked-files.ts'
import { emailOf, good, idIn, type Caller } from '../server/test-office.ts'
import { bytesAt, sends, sharesWith, takesFrom } from './marked-files.ts'
import { everyWord, words, wordsIn } from './marked-words.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'
import { crowd, type Crowd } from './people-at-the-door.ts'
import { wordsInBytes } from './words-in-bytes.ts'

type Kind = 'book' | 'openBook' | 'deck' | 'report'
interface Wish {
  readonly says: string
  readonly of: Kind
  readonly input: Readonly<Record<string, unknown>>
  readonly shows?: string
  readonly locked?: boolean
}
const office: Readonly<Record<Kind, string>> = {
  book: words.cell.word,
  openBook: words.cell.word,
  deck: words.slide.word,
  report: words.paragraph.word,
}
const kinds = ['book', 'deck', 'report'] as const
const wishes: readonly Wish[] = [
  ...(['tsv', 'ods', 'xls', 'xlsb'] as const).map((format): Wish => ({
    says: format,
    of: format === 'xls' || format === 'xlsb' ? 'openBook' : 'book',
    input: { format },
    shows: words.cell.word,
  })),
  ...(['xls', 'xlsb'] as const).map((format): Wish => ({
    says: `${format} of one sheet`,
    of: 'openBook',
    input: { format, place: words.sheet.word },
    shows: words.cell.word,
  })),
  ...(['doc', 'odt', 'rtf', 'html'] as const).map((format): Wish => ({
    says: format,
    of: 'report',
    input: { format },
    shows: words.paragraph.word,
  })),
  ...kinds.map((of): Wish => ({ says: `jpeg of the ${of}`, of, input: { format: 'jpeg' } })),
  ...(['png', 'jpeg'] as const).map((format): Wish => ({
    says: `${format} of every slide`,
    of: 'deck',
    input: { format, slides: {} },
  })),
  {
    says: 'one slide in PowerPoint',
    of: 'deck',
    input: { format: 'office', place: 'Slide 1' },
    shows: words.slide.word,
  },
  { says: 'handout', of: 'deck', input: { format: 'pdf', slides: { layout: 'handouts3' } } },
  ...kinds.map((of): Wish => ({
    says: `locked copy of the ${of}`,
    of,
    input: { format: 'office' },
    shows: office[of],
    locked: true,
  })),
  { says: 'locked xlsb', of: 'openBook', input: { format: 'xlsb' }, shows: words.cell.word, locked: true },
]
const named: readonly Wish[] = [
  ...wishes,
  { says: 'csv', of: 'book', input: { format: 'csv' } },
  ...kinds.flatMap((of): readonly Wish[] => [
    { says: `office file of the ${of}`, of, input: { format: 'office' } },
    { says: `pdf of the ${of}`, of, input: { format: 'pdf' } },
  ]),
]
const noKey = `ek_${'0'.repeat(64)}`
const beyond = (role: Role): ReadonlySet<string> =>
  new Set(everyWord.filter((w) => !atLeast(role, w.least)).map((w) => w.word))
const isZip = (bytes: Uint8Array): boolean => bytes[0] === 0x50 && bytes[1] === 0x4b
function packedIn(text: string): readonly Uint8Array[] {
  const hex = text.match(/(?:[0-9a-f]{2}\s*){64,}/gi) ?? [],
    base64 = [...text.matchAll(/;base64,([A-Za-z0-9+/=]+)/g)].map((found) => found[1] ?? '')
  return [
    ...hex.map((run) => new Uint8Array(Buffer.from(run.replace(/\s/g, ''), 'hex'))),
    ...base64.map((run) => new Uint8Array(Buffer.from(run, 'base64'))),
  ]
}
function found(bytes: Uint8Array): readonly string[] {
  const inside = isZip(bytes)
    ? [...unpackFiles(bytes)].flatMap(([path, part]) => [...wordsIn(path), ...found(part)])
    : packedIn(Buffer.from(bytes).toString('latin1')).flatMap((part) => wordsInBytes(part))
  return [...wordsInBytes(bytes), ...inside].map((said) => said.trim().split(' ').at(-1) ?? '')
}
const opened = (bytes: Uint8Array): Uint8Array =>
  unlockedFile(new Map(compoundParts(bytes).map((part) => [part.path, part.bytes])), password)

describe('every other format of a download', () => {
  let its: RealOffice, all: Crowd, files: Readonly<Record<Kind, string>>
  beforeAll(async () => {
    its = await realOffice()
    all = await crowd(its)
    const { boss } = all.acme,
      full = await bytesAt(await boss.do('download', { id: all.files.book, format: 'office' })),
      openBook = idIn(
        await boss.do('create', {
          type: 'spreadsheet',
          title: words.bookTitle.word,
          asNew: true,
          from: await sends(boss, 'open.xlsx', full),
        }),
      )
    const past = `${words.sheet.word}!A9`
    await boss.edit(openBook, [{ edit: 'setSheetView', sheet: words.hiddenSheet.word, hidden: false }])
    await boss.edit(openBook, [{ edit: 'setCells', at: past, values: [[words.past.word]] }])
    await boss.edit(openBook, [{ edit: 'setCells', at: past, values: [['gone']] }])
    for (const [name, role] of [
      ['vic', 'viewer'],
      ['com', 'commenter'],
      ['edi', 'editor'],
    ] as const)
      await sharesWith(boss, openBook, emailOf(all.acme, name), role)
    files = { ...all.files, openBook }
  }, 600_000)
  afterAll(async () => {
    await its.close()
  })
  const asks = async (who: Caller, { of, input }: Wish, more: Readonly<Record<string, unknown>> = {}) => {
    its.clock.passes(2_000)
    return who.send('download', { id: files[of], ...input, ...more })
  }
  const linkFor = async (who: Caller, wish: Wish): Promise<string> => idIn(good(await asks(who, wish)), 'url')
  const takes = (url: string, { locked = false }: Wish): Promise<Response> => {
    its.clock.passes(60_000)
    return locked ? takesLocked(url, { password }) : fetch(url)
  }
  const copyFor = async (who: Caller, wish: Wish): Promise<Uint8Array> => {
    const answer = await takes(await linkFor(who, wish), wish)
    expect(answer.status, wish.says).toBe(200)
    const bytes = new Uint8Array(await answer.arrayBuffer())
    if (wish.locked !== true) return bytes
    expect(found(bytes), wish.says).toEqual([])
    return opened(bytes)
  }
  const openTo = async (url: string, wish: Wish, says: string): Promise<readonly unknown[]> => {
    const answer = await takes(url, wish),
      said = wordsIn(await answer.text())
    return answer.status === 404 && said.length === 0 ? [] : [[says, wish.says, answer.status, said]]
  }

  it('P04 answers a stranger and a member without access in each format as if the file did not exist [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const wrong: unknown[] = []
    for (const { name, who } of all.outsiders)
      if (who !== undefined)
        for (const wish of wishes) {
          const there = await asks(who, wish),
            not = await asks(who, wish, { id: `a_${'z'.repeat(22)}` })
          if (
            !isRefusal(there) ||
            JSON.stringify(there) !== JSON.stringify(not) ||
            wordsIn(JSON.stringify(there)).length > 0
          )
            wrong.push([name, wish.says, there, not])
        }
    expect(wrong).toEqual([])
  }, 900_000)
  it('P08 P12 leaves nothing beyond the role of a viewer or a commenter in a clean copy of each format [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const wrong: unknown[] = []
    for (const [who, role] of [
      [all.people.vic, 'viewer'],
      [all.people.com, 'commenter'],
    ] as const) {
      const hidden = beyond(role)
      for (const wish of wishes) {
        const copy = found(await copyFor(who, wish))
        if (wish.shows !== undefined) expect(copy, `${wish.says} for a ${role}`).toContain(wish.shows)
        const seen = [...new Set(copy.filter((word) => hidden.has(word)))]
        if (seen.length > 0) wrong.push([role, wish.says, seen])
      }
    }
    expect(wrong).toEqual([])
  }, 900_000)
  it('P08 finds hidden words in the full copy of an editor, so that a clean copy is known to be clean [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const hidden = beyond('commenter'),
      seen: Record<string, readonly string[]> = {}
    for (const wish of wishes)
      if (wish.shows !== undefined)
        seen[wish.says] = [...new Set(found(await copyFor(all.people.edi, wish)).filter((word) => hidden.has(word)))]
    const known = [
      ['doc', words.hiddenText, words.deletedText],
      ['one slide in PowerPoint', words.speaker, words.strangePart],
      ['locked copy of the book', words.note, words.strangePart],
      ['locked copy of the deck', words.speaker, words.strangePart],
      ['locked copy of the report', words.hiddenText, words.strangePart],
    ] as const
    for (const [says, ...hides] of known)
      expect(
        hides.filter(({ word }) => seen[says]?.includes(word) !== true),
        says,
      ).toEqual([])
  }, 900_000)
  it('P08 F01 names each copy after the title of now and tells a viewer nothing of the uploaded name [cap:DO-69] [cap:DO-70] [cap:DO-71]', async () => {
    const titles: Readonly<Record<Kind, string>> = {
        book: words.bookTitle.word,
        openBook: words.bookTitle.word,
        deck: words.deckTitle.word,
        report: words.reportTitle.word,
      },
      wrong: unknown[] = []
    for (const [who, role] of [
      [all.people.vic, 'viewer'],
      [all.people.edi, 'editor'],
    ] as const)
      for (const wish of named) {
        const answer = await takes(await linkFor(who, wish), wish),
          name = decodeURIComponent(answer.headers.get('content-disposition') ?? ''),
          bytes = new Uint8Array(await answer.arrayBuffer()),
          inside = new Set(found(wish.locked === true ? opened(bytes) : bytes)),
          title = titles[wish.of]
        if (!name.includes(title) || name.includes(words.upload.word) || inside.has(words.upload.word))
          wrong.push([role, wish.says, name, [...inside]])
      }
    expect(wrong).toEqual([])
  }, 900_000)
  it('P08 refuses XLS and XLSB copies of a workbook with a hidden sheet without a word of it [cap:SH-75] [cap:SH-78]', async () => {
    for (const format of ['xls', 'xlsb'] as const)
      for (const who of [all.people.vic, all.people.edi]) {
        const answer = await asks(who, { says: format, of: 'book', input: { format } })
        expect(answer).toMatchObject({ refused: 'unsupported' })
        expect(wordsIn(JSON.stringify(answer))).toEqual([])
      }
  })
  it('P08 refuses a viewer an older version, a draft and speaker notes in each format [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const { vic } = all.people,
      { draft } = all.files,
      open: unknown[] = []
    for (const wish of wishes) {
      const older = await asks(vic, wish, { revision: 1 })
      if (!isRefusal(older)) open.push([wish.says, 'older version'])
      if (wish.of === 'book' && !isRefusal(await asks(vic, wish, { draft }))) open.push([wish.says, 'draft'])
    }
    const notes = await asks(vic, { says: 'notes', of: 'deck', input: { format: 'pdf', slides: { layout: 'notes' } } })
    if (!isRefusal(notes)) open.push(['speaker notes'])
    expect(open).toEqual([])
  }, 900_000)
  it('P04 opens the link of each format only with its own key, once, and until it ends [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const { edi } = all.people,
      other = new URL(await linkFor(edi, { says: 'csv', of: 'book', input: { format: 'csv' } })).searchParams.get(
        'key',
      ),
      open: unknown[] = []
    for (const wish of wishes) {
      const url = await linkFor(edi, wish),
        id = new URL(url).pathname.split('/').at(-1)
      open.push(
        ...(await openTo(url.replace(/key=.*/, `key=${noKey}`), wish, 'a guessed key')),
        ...(await openTo(url.replace(/key=.*/, `key=${other}`), wish, 'the key of another download')),
        ...(await openTo(url.replace(/\?key=.*/, ''), wish, 'no key')),
      )
      const late = await its.place.database.ask(
        "update export set ends_at = now() - interval '1 second' where id = $1 returning id",
        [id],
      )
      expect(late).toHaveLength(1)
      open.push(...(await openTo(url, wish, 'a link that has ended')))
      const once = await linkFor(edi, wish)
      expect((await takes(once, wish)).status, wish.says).toBe(200)
      open.push(...(await openTo(once, wish, 'a link that was used')))
    }
    expect(open).toEqual([])
  }, 900_000)
  it('P04 P06 shuts the link of each format when the person has lost the file [cap:DO-70] [cap:DO-71] [cap:SH-79]', async () => {
    const { acme, people } = all,
      given = [files.book, files.openBook, files.deck, files.report],
      email = emailOf(acme, 'otto'),
      links: (readonly [Wish, string])[] = [],
      open: unknown[] = []
    for (const id of given) await sharesWith(acme.boss, id, email, 'viewer')
    for (const wish of wishes) links.push([wish, await linkFor(people.otto, wish)])
    for (const id of given) await takesFrom(acme.boss, id, email)
    for (const [wish, url] of links) open.push(...(await openTo(url, wish, 'a link of somebody who lost the file')))
    expect(links).toHaveLength(wishes.length)
    expect(open).toEqual([])
  }, 900_000)
})
