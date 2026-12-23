import { readFile } from 'node:fs/promises'
import { isRefusal, type SlideOutput } from '@office/core'
import { pages, readDeck, saveSnapshot, type DeckReader } from '@office/deck'
import { loadFonts, type Instruction } from '@office/draw'
import { checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, changedFile, filled, partsWith, reopened, TryDeck } from './try-deck.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
type Words = Extract<Instruction, { readonly kind: 'glyphs' }>
const wordsIn = (all: readonly Instruction[]): readonly Words[] =>
  all.flatMap((i) => (i.kind === 'glyphs' ? [i] : 'inside' in i ? wordsIn(i.inside) : []))
function printed(deck: DeckReader, layout: SlideOutput['layout']): readonly (readonly Words[])[] {
  const all = pages(deck, undefined, fonts, { layout })
  if (isRefusal(all)) throw new Error(all.message)
  return Array.from({ length: all.count }, (_, i) =>
    (all.page(i)?.instructions ?? []).flatMap((item) => (item.kind === 'group' ? [] : wordsIn([item]))),
  )
}
const lines = (page: readonly Words[] = []): string => page.map((w) => w.text).join('|')
const box = (id: number, type: string, x: number, text: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type} Placeholder ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="2971800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p>${text === '' ? '' : `<a:r><a:rPr lang="en-GB" b="1"/><a:t>${text}</a:t></a:r>`}<a:endParaRPr lang="en-GB"/></a:p></p:txBody></p:sp>`
const onNotes =
  '<p:sp><p:nvSpPr><p:cNvPr id="8" name="Header Placeholder 7"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-GB"/><a:t>Only this page</a:t></a:r></a:p></p:txBody></p:sp>'
const rich =
  '<a:p><a:r><a:rPr lang="en-GB"/><a:t>Say it </a:t></a:r><a:r><a:rPr lang="en-GB" b="1"/><a:t>slowly</a:t></a:r></a:p><a:p><a:pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr><a:r><a:rPr lang="en-GB" i="1" sz="1600"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:rPr><a:t>Then pause</a:t></a:r></a:p>'
function brought({ header = 'Board copy', own = false } = {}): TryDeck {
  const file = filled()
  file.does(
    { edit: 'setNotes', slide: 'Slide 2', text: 'Second notes' },
    { edit: 'setPrintMaster', kind: 'handout', slots: 2 },
  )
  let first = true
  const bytes = changedFile(asFile(file.deck), (path, text) => {
    if (/(notes|handout)Masters\/[^/]+\.xml$/.test(path))
      return text.replace('</p:spTree>', box(21, 'hdr', 0, header) + box(22, 'ftr', 3884613, '') + '</p:spTree>')
    if (!/notesSlides\/[^/]+\.xml$/.test(path) || !text.includes('Say this slowly') || !first) return text
    first = false
    const body = text.replace(/<a:p\b(?:(?!<\/a:p>)[^])*Say this slowly[^]*?<\/a:p>/, rich)
    return own ? body.replace('</p:spTree>', onNotes + '</p:spTree>') : body
  })
  return new TryDeck(saveSnapshot(readDeck(bytes).deck))
}
const headers = (deck: DeckReader, kind: string): number => {
  const file = OfficePackage.open(asFile(deck)),
    path = file.paths.find((p) => p.includes(`${kind}Masters/`) && p.endsWith('.xml')) ?? ''
  return textOfBytes(file.bytes(path) ?? new Uint8Array()).match(/type="hdr"/g)?.length ?? 0
}

it('R01 prints speaker notes with their bold words, lists, colours and sizes [cap:SL-61]', () => {
  const [page = []] = printed(brought().deck, 'notes'),
    look = (text: string) => page.find((w) => w.text.includes(text))
  expect(lines(page)).toContain('\u2022')
  expect(look('slowly')?.font).toMatchObject({ bold: true, italic: false })
  expect(look('Say it')?.font.bold).toBe(false)
  expect(look('Then pause')).toMatchObject({ size: 16, colour: '#C00000', font: { italic: true } })
  expect(look('Say it')?.font.family).toBe(look('slowly')?.font.family)
  expect(look('Say it')?.size).toBe(12)
})
it('R01 runs long notes on without losing or repeating a line [cap:SL-61]', () => {
  const file = brought(),
    all = Array.from({ length: 90 }, (_, i) => `Line ${i + 1} of the notes`)
  file.does({ edit: 'setNotes', slide: 'Slide 1', text: all.join('\n') })
  const sheets = printed(file.deck, 'notes'),
    found = sheets.flatMap(
      (page) =>
        page
          .map((w) => w.text)
          .join('')
          .match(/Line \d+ of the notes/g) ?? [],
    )
  expect(sheets.length).toBeGreaterThan(3)
  expect(found).toEqual(all)
})
it('R01 prints the header of an imported master, and that of one page where it has its own [cap:SL-62]', () => {
  const { deck } = brought({ own: true })
  expect(
    printed(deck, 'notes').map((p) => [lines(p).includes('Board copy'), lines(p).includes('Only this page')]),
  ).toEqual([
    [false, true],
    [true, false],
    [true, false],
  ])
  expect(printed(deck, 'handouts').map((p) => lines(p).includes('Board copy'))).toEqual([true, true])
})
it('R01 changes the header that a master already has and keeps its look, also after undo and reopening [cap:SL-62]', () => {
  const file = brought(),
    before = file.save()
  const change = file.does({ edit: 'setPrintMaster', kind: 'notes', header: 'For the chair', footer: 'Draft' })
  const again = reopened(file.deck),
    [first = []] = printed(again, 'notes')
  expect(lines(first)).toContain('For the chair')
  expect(lines(first)).toContain('Draft')
  expect(lines(first)).not.toContain('Board copy')
  expect(headers(again, 'notes')).toBe(1)
  const [path = ''] = partsWith(asFile(again), 'For the chair'),
    xml = textOfBytes(OfficePackage.open(asFile(again)).bytes(path) ?? new Uint8Array())
  expect(xml).toMatch(/<a:rPr lang="en-GB" b="1"\/>\s*<a:t>For the chair/)
  expect(xml).toContain('<a:ext cx="2971800" cy="457200"/>')
  expect(lines(printed(again, 'handouts')[0])).toContain('Board copy')
  expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
  file.does({ edit: 'setPrintMaster', kind: 'notes', header: '' })
  expect([lines(printed(file.deck, 'notes')[0]).includes('For the chair'), headers(file.deck, 'notes')]).toEqual([
    false,
    1,
  ])
  file.shared.takeBack(file.does({ edit: 'setPrintMaster', kind: 'notes', header: 'Again' }))
  file.does({ edit: 'setPrintMaster', kind: 'notes', header: 'For the chair' })
  expect(change.edits.length).toBeGreaterThan(0)
  const other = new TryDeck(before),
    undone = other.does({ edit: 'setPrintMaster', kind: 'notes', header: 'For the chair', footer: 'Draft' })
  other.shared.takeBack(undone)
  expect(lines(printed(other.deck, 'notes')[0])).toContain('Board copy')
})
const partOf = (deck: DeckReader, words: RegExp): string => {
  const file = OfficePackage.open(asFile(deck)),
    path = file.paths.find((p) => words.test(p)) ?? ''
  return textOfBytes(file.bytes(path) ?? new Uint8Array())
}
const placeholders = (deck: DeckReader): readonly string[] =>
  [...partOf(deck, /handoutMasters\/[^/]+\.xml$/).matchAll(/<p:ph type="(\w+)"/g)].map(([, type = '']) => type)
const perPage = (deck: DeckReader): unknown => /prnWhat="(\w+)"/.exec(partOf(deck, /presProps[^/]*\.xml$/))?.[1]

it('R01 keeps slide pictures out of the handout master, because PowerPoint then discards all of it [cap:SL-62] [cap:CMD-DECK-SET-PRINT-MASTER]', () => {
  const file = filled(),
    change = file.does({ edit: 'setPrintMaster', kind: 'handout', header: 'For the board', footer: 'Draft', slots: 2 })
  expect(placeholders(file.deck)).toEqual(['hdr', 'ftr'])
  expect(perPage(file.deck)).toBe('handouts2')
  expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
  const again = reopened(file.deck)
  expect(printed(again, 'handouts')).toHaveLength(Math.ceil(again.slides.length / 2))
  expect(lines(printed(again, 'handouts')[0])).toContain('For the board')
  file.does({ edit: 'setPrintMaster', kind: 'handout', header: 'For everyone' })
  expect(perPage(file.deck)).toBe('handouts2')
  file.does({ edit: 'setShow', loop: true })
  expect(perPage(file.deck)).toBe('handouts2')
  const shown = filled()
  shown.does({ edit: 'setShow', loop: true })
  const looped = shown.save(),
    handout = shown.does({ edit: 'setPrintMaster', kind: 'handout', slots: 6 })
  for (const { deck } of [file, shown])
    expect(partOf(deck, /presProps[^/]*\.xml$/)).toMatch(/<p:prnPr prnWhat="handouts[26]"\/><p:showPr loop="1"/)
  shown.shared.takeBack(handout)
  expect(Buffer.compare(shown.save(), looped)).toBe(0)
  const other = filled(),
    before = other.save()
  other.shared.takeBack(
    other.does({ edit: 'setPrintMaster', kind: 'handout', header: 'For the board', footer: 'Draft', slots: 2 }),
  )
  expect(Buffer.compare(other.save(), before)).toBe(0)
  expect(change.edits.length).toBeGreaterThan(0)
})
it('R01 repairs the handout master of a deck that an earlier version saved and keeps its header [cap:SL-62]', () => {
  const file = filled()
  file.does({ edit: 'setPrintMaster', kind: 'handout', header: 'For the board' })
  const slot = (id: number): string =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Office handout slide ${id - 30}"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="${id}"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>`,
    clean = changedFile(asFile(file.deck), (path, text) =>
      /handoutMasters\/[^/]+\.xml$/.test(path)
        ? text.replace(/<p:sp>(?:(?!<\/p:sp>)[^])*type="sldImg"[^]*?<\/p:sp>/g, '')
        : text,
    ),
    old = changedFile(clean, (path, text) =>
      /handoutMasters\/[^/]+\.xml$/.test(path)
        ? text.replace('</p:spTree>', slot(31) + slot(32) + '</p:spTree>')
        : text,
    ),
    { deck } = readDeck(old)
  expect(printed(deck, 'handouts')).toHaveLength(Math.ceil(deck.slides.length / 2))
  expect(placeholders(deck)).toEqual(['hdr'])
})
