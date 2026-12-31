import { Schema } from 'effect'
import { ArtifactId, isRefusal, type Role } from '@office/core'
import {
  changed,
  changeFor,
  copy,
  differences,
  endings,
  guarded,
  openSnapshot,
  read,
  readDeck,
  readOffice,
  saveSnapshot,
  searchEntries,
  snapshotFor,
  writeDeck,
  writeOffice,
  type DeckReader,
} from '@office/deck'
import { checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { asFile, changedFile, filled, partsWith, reopened, TryDeck } from './try-deck.ts'
import { slideText, withSlide } from './known-decks.ts'
import { oldFile } from './ppt-file.ts'

const start = filled().save(),
  source = Schema.decodeUnknownSync(ArtifactId)('a_1')
const all = (bytes: Uint8Array): string => {
  const file = OfficePackage.open(bytes)
  return file.paths.map((path) => `${path}\n${textOfBytes(file.bytes(path) ?? new Uint8Array())}`).join('\n')
}
const said = (deck: DeckReader, role: Role): string => {
  const part = read(deck, { what: 'content', place: undefined, after: undefined, limit: 1_000, role })
  return isRefusal(part) ? part.message : (part.text ?? []).map((t) => `${t.place}: ${t.text}`).join('\n')
}

describe('files', () => {
  it('F01 gives back each byte of a file that nobody changed', () => {
    const file = asFile(new TryDeck(start).deck),
      odd = changedFile(file, (path, text) =>
        path.includes('slide-') ? text.replace('<p:cSld>', '<p:cSld >').replaceAll('"/>', '" />') : text,
      )
    const { deck } = readDeck(odd),
      back = OfficePackage.open(asFile(deck)),
      first = OfficePackage.open(odd)
    expect(back.paths).toEqual(first.paths)
    expect(
      first.paths.filter(
        (path) =>
          textOfBytes(first.bytes(path) ?? new Uint8Array()) !== textOfBytes(back.bytes(path) ?? new Uint8Array()),
      ),
    ).toEqual([])
  })
  it('F02 changes one text and leaves every other part as it was', () => {
    const first = asFile(new TryDeck(start).deck),
      file = new TryDeck(saveSnapshot(readDeck(first).deck))
    file.does({ edit: 'setText', at: 'Slide 2/Title 1', text: 'Other' })
    const before = OfficePackage.open(first),
      after = OfficePackage.open(asFile(file.deck))
    expect(
      after.paths.filter(
        (path) =>
          textOfBytes(before.bytes(path) ?? new Uint8Array()) !== textOfBytes(after.bytes(path) ?? new Uint8Array()),
      ),
    ).toHaveLength(1)
  })
  it('D11 saves the notes and the chart that were added to a slide of somebody else', () => {
    const file = new TryDeck(saveSnapshot(readDeck(asFile(new TryDeck(start).deck)).deck))
    file.does(
      { edit: 'setNotes', slide: 'Slide 2', text: 'Say it' },
      { edit: 'setText', at: 'Slide 3/TextBox 4', text: 'x' },
      {
        edit: 'addChart',
        on: 'Slide 2',
        kind: 'column',
        title: 'New',
        data: { labels: ['1'], series: [{ name: 'A', values: [1] }] },
      },
    )
    const again = reopened(file.deck),
      notes = read(again, { what: 'content', place: 'Slide 2/Notes', after: undefined, limit: 9, role: 'editor' })
    expect([
      isRefusal(notes) ? notes.message : notes.text?.map((t) => t.text),
      checkPackage(OfficePackage.open(asFile(file.deck))),
    ]).toEqual([['Say it'], []])
  })
  it('F02 names no part twice when another program wrote the list of types with a prefix', () => {
    const odd = changedFile(asFile(new TryDeck(start).deck), (path, text) =>
        path === '[Content_Types].xml'
          ? text
              .replace('<Types xmlns=', '<ns0:Types xmlns:ns0=')
              .replace('</Types>', '</ns0:Types>')
              .replace(/<(Default|Override) /g, '<ns0:$1 ')
          : text,
      ),
      types = (bytes: Uint8Array): string =>
        textOfBytes(OfficePackage.open(bytes).bytes('[Content_Types].xml') ?? new Uint8Array())
    expect(types(asFile(readDeck(odd).deck))).toBe(types(odd))
    const file = new TryDeck(saveSnapshot(readDeck(odd).deck))
    file.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
    expect([types(odd).includes('<ns0:Override '), checkPackage(OfficePackage.open(asFile(file.deck)))]).toEqual([
      true,
      [],
    ])
  })
  it('F05 gives each layout a footer and a date with a letter in them, because LibreOffice takes their look from there', () => {
    const file = OfficePackage.open(new TryDeck().deck.slides.length === 0 ? asFile(new TryDeck().deck) : start),
      places = file.paths
        .filter((p) => /slideLayouts\/\w+\.xml$/.test(p))
        .flatMap((p) =>
          [
            ...textOfBytes(file.bytes(p) ?? new Uint8Array()).matchAll(
              /<p:sp>(?:(?!<\/p:sp>).)*type="(?:ftr|dt)".*?<\/p:sp>/gs,
            ),
          ].map(([shape]) => shape.includes('<a:t> </a:t>')),
        )
    expect([places.length > 0, places.every(Boolean)]).toEqual([true, true])
  })
  it('F04 refuses damaged files and files of another kind with words', () => {
    const good = asFile(new TryDeck(start).deck),
      cut = changedFile(good, (path, text) => (path === 'ppt/presentation.xml' ? text.slice(0, 300) : text))
    for (const bytes of [new Uint8Array(), new TextEncoder().encode('%PDF-1.7'), good.slice(0, 900), cut])
      expect(readOffice(bytes, 'x.pptx')).toMatchObject({ refused: 'invalid' })
  })
  it('F01 opens and saves each kind of file that it offers, and gives a viewer one without macros', () => {
    const good = asFile(new TryDeck(start).deck),
      from = 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
      office = 'application/vnd.openxmlformats-officedocument.presentationml',
      macros = 'application/vnd.ms-powerpoint'
    const kinds: readonly (readonly [string, string, string])[] = [
      ['pptx', from, 'pptx'],
      ['potx', `${office}.template.main+xml`, 'potx'],
      ['ppsx', `${office}.slideshow.main+xml`, 'ppsx'],
      ['pptm', `${macros}.presentation.macroEnabled.main+xml`, 'pptx'],
      ['potm', `${macros}.template.macroEnabled.main+xml`, 'potx'],
      ['ppsm', `${macros}.slideshow.macroEnabled.main+xml`, 'ppsx'],
    ]
    expect([...endings].sort()).toEqual([...kinds.map(([ending]) => ending), 'ppt'].sort())
    const old = readOffice(oldFile({ slides: [{ boxes: [] }] }), 'x.ppt'),
      now = isRefusal(old)
        ? old
        : writeOffice(openSnapshot(old.snapshot), { copy: 'full', format: 'office', place: undefined })
    expect(now).toMatchObject({ ending: 'pptx', type: `${office}.presentation` })
    for (const [ending, type, plain] of kinds) {
      const bytes = changedFile(good, (path, text) =>
          path === '[Content_Types].xml' ? text.replace(from, type) : text,
        ),
        arrived = readOffice(bytes, `x.${ending}`)
      if (isRefusal(arrived)) throw new Error(`${ending}: ${arrived.message}`)
      const deck = openSnapshot(arrived.snapshot),
        full = writeOffice(deck, { copy: 'full', format: 'office', place: undefined }),
        clean = writeOffice(openSnapshot(snapshotFor(deck, 'viewer')), {
          copy: 'clean',
          format: 'office',
          place: undefined,
        })
      if (isRefusal(full) || isRefusal(clean)) throw new Error('It was not written')
      expect([full.ending, clean.ending, readDeck(clean.bytes).deck.slides.length]).toEqual([ending, plain, 3])
      expect([
        all(full.bytes).includes(type),
        clean.type.includes('macroEnabled'),
        all(clean.bytes).includes('macroEnabled'),
      ]).toEqual([true, false, false])
    }
    expect(
      readOffice(
        changedFile(good, (path, text) =>
          path === '[Content_Types].xml' ? text.replace(from, `${macros}.addin.macroEnabled.main+xml`) : text,
        ),
        'x.ppam',
      ),
    ).toMatchObject({ refused: 'invalid' })
  })
  it('F05 keeps parts and content that we do not know, also when the slide changes', () => {
    const odd = withSlide(asFile(new TryDeck(start).deck), 1, (xml) =>
      xml.replace(
        '</p:cSld>',
        '<p:extLst><p:ext uri="{11111111-2222-4333-8444-555555555555}"><n:new xmlns:n="urn:new" a="1"><n:in>kept</n:in></n:new></p:ext></p:extLst></p:cSld>',
      ),
    )
    const file = new TryDeck(saveSnapshot(readDeck(odd).deck))
    file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: 'Other' })
    expect(slideText(asFile(file.deck), 1)).toContain('<n:in>kept</n:in>')
    expect(partsWith(writeDeck(file.deck, { copy: 'clean' }).bytes, 'kept')).toEqual([])
  })
  it('F08 finds its own slides, shapes, links and comments again in a file that came back', () => {
    const file = new TryDeck(start, { linked: { number: 5, shown: '5.0', mark: 'q|one' } })
    file.does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    const again = reopened(file.deck)
    expect([again.slides.map((s) => s.id), JSON.stringify(again.margin)]).toEqual([
      file.deck.slides.map((s) => s.id),
      JSON.stringify(openSnapshot(file.save()).margin),
    ])
    const without = readDeck(
      changedFile(asFile(file.deck), (path, text) =>
        path.startsWith('customXml/item1') ? text.replace(/<[^?][\s\S]*/, '<gone/>') : text,
      ),
    ).deck
    expect([without.slides.length, without.margin.links.length]).toEqual([3, 0])
  })
  it('P08 gives a clean copy without notes, comments, sources, the workbook of a chart, or who wrote it', () => {
    const { deck } = new TryDeck(start),
      full = all(asFile(deck)),
      clean = all(writeDeck(deck, { copy: 'clean' }).bytes),
      secrets = ['Say this slowly', 'Really?', 'example.com/report', 'embeddings/']
    expect(secrets.map((s) => [full.includes(s), clean.includes(s)])).toEqual(secrets.map(() => [true, false]))
    expect(clean).toContain('Revenue grew 12%')
    expect(readDeck(writeDeck(deck, { copy: 'clean' }).bytes).deck.slides).toHaveLength(3)
  })
  it('P08 leaves out slides that were deleted, in every copy', () => {
    const file = new TryDeck(start)
    file.does(
      { edit: 'setText', at: 'Slide 2/Title 1', text: 'Forget me' },
      { edit: 'deleteSlides', slides: ['Slide 2'] },
    )
    for (const bytes of [
      asFile(file.deck),
      writeDeck(file.deck, { copy: 'clean' }).bytes,
      snapshotFor(file.deck, 'viewer'),
      copy(file.deck, { role: 'editor', from: source }),
    ])
      expect(partsWith(bytes, 'Forget me')).toEqual([])
  })
  it('F11 says which linked numbers are not current in a download', () => {
    const file = new TryDeck(start, { linked: { number: 5, shown: '5.0', mark: 'q|one' } })
    file.does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_1', address: 'Model!C12' })
    expect(writeOffice(file.deck, { copy: 'full', format: 'office', place: undefined })).toMatchObject({
      ending: 'pptx',
      notCurrent: [],
    })
    expect(writeOffice(file.deck, { copy: 'full', format: 'csv', place: undefined })).toMatchObject({
      refused: 'invalid',
    })
    expect(endings).toContain('pptm')
  })
})

describe('what each person may see', () => {
  it('P11 sends a viewer no notes or comments, a commenter the comments, and an editor all of it', () => {
    const { deck } = new TryDeck(start),
      has = (role: Role): readonly boolean[] =>
        ['Say this slowly', 'Really?', 'Revenue grew'].map(
          (text) => partsWith(snapshotFor(deck, role), text).length > 0,
        )
    expect([has('viewer'), has('commenter'), has('editor')]).toEqual([
      [false, false, true],
      [false, true, true],
      [true, true, true],
    ])
    expect([
      said(deck, 'viewer').includes('slowly'),
      said(deck, 'commenter').includes('slowly'),
      said(deck, 'editor').includes('slowly'),
    ]).toEqual([false, false, true])
  })
  it('P11 sends live changes without notes and comments, and asks to open again where a change holds more', () => {
    const file = new TryDeck(start),
      change = file.does(
        { edit: 'setNotes', slide: 'Slide 1', text: 'secret' },
        { edit: 'addComment', at: 'Slide 1/Title 1', text: 'private' },
        { edit: 'setText', at: 'Slide 1/Title 1', text: 'Open' },
      )
    const seen = [
      changeFor(change, 'viewer', file.deck),
      changeFor(change, 'commenter', file.deck),
      changeFor(change, 'editor', file.deck),
    ].map((c) => JSON.stringify(c))
    expect(
      seen.map((c) => [c.includes('secret'), c.includes('private'), c.includes('Open'), c.includes('Say this slowly')]),
    ).toEqual([
      [false, false, true, false],
      [false, true, true, false],
      [true, true, true, true],
    ])
    const twice = JSON.stringify(
      changeFor(file.does({ edit: 'duplicateSlide', slide: 'Slide 1' }), 'viewer', file.deck),
    )
    expect([twice.includes('addSlide'), twice.includes('secret'), twice.includes('Open')]).toEqual([true, false, true])
    expect(
      changeFor(
        file.does({
          edit: 'setChartData',
          chart: 'Slide 4/Chart 6',
          data: { labels: ['x'], series: [{ name: 'S', values: [1] }] },
        }),
        'viewer',
        file.deck,
      ),
    ).toBe('open it again')
  })
  it('P12 copies for a viewer only what a viewer sees, and remembers for an editor where notes came from', () => {
    const { deck } = new TryDeck(start),
      viewer = openSnapshot(copy(deck, { role: 'viewer', from: source })),
      editor = openSnapshot(copy(deck, { role: 'editor', from: source }))
    expect([guarded(viewer), partsWith(saveSnapshot(viewer), 'slowly')]).toEqual([[], []])
    expect(guarded(editor)).toEqual([
      { place: 'Slide 1/Title 1', what: 'comment', role: 'commenter', from: 'a_1' },
      { place: 'Slide 1/Notes', what: 'speaker note', role: 'editor', from: 'a_1' },
      { place: 'Slide 3/Chart 6', what: 'workbook', role: 'editor', from: 'a_1' },
    ])
    expect(guarded(deck).map((g) => g.from)).toEqual([undefined, undefined, undefined])
  })
  it('P04 marks notes as for editors and comments as for commenters in a search', () => {
    const entries = searchEntries(new TryDeck(start).deck),
      role = (text: string): unknown => entries.find((e) => e.text.includes(text))?.role
    expect([role('slowly'), role('Really?'), role('Revenue grew'), role('131')]).toEqual([
      'editor',
      'commenter',
      'viewer',
      'viewer',
    ])
  })
})

describe('what changed', () => {
  it('T06 names the places of a change and their text now', () => {
    const file = new TryDeck(start),
      change = file.does(
        { edit: 'setText', at: 'Slide 2/Table 2/B2', text: '121' },
        { edit: 'setNotes', slide: 'Slide 3', text: 'New' },
        { edit: 'addSlide', layout: 'Title Only', where: 'start', title: 'First' },
      )
    const asked = { read: new Set<string>(), most: 40 }
    expect(changed(file.deck, change, asked).places.map((c) => [c.shownAt, c.text])).toEqual([
      ['Slide 1', 'First'],
      ['Slide 3/Table 2/B2', '121'],
      ['Slide 4/Notes', 'New'],
    ])
    const gone = file.does({ edit: 'deleteShapes', shapes: ['Slide 3/Table 2'] })
    expect(
      changed(file.deck, gone, asked)
        .places.map((c) => c.shownAt)
        .filter((at) => at.includes('Table')),
    ).toEqual([])
  })
  it('T07 compares two versions slide by slide, shape by shape and cell by cell', () => {
    const before = openSnapshot(start),
      file = new TryDeck(start)
    expect(differences(before, file.deck)).toEqual([])
    file.does(
      { edit: 'setText', at: 'Slide 2/Table 2/B2', text: '121' },
      { edit: 'setPosition', shapes: ['Slide 3/TextBox 4'], x: 99 },
      { edit: 'setShapeStyle', shapes: ['Slide 1/Title 1'], look: { fill: '#FF0000' } },
      { edit: 'setAxis', chart: 'Slide 3/Chart 6', axis: 'values', most: 500 },
      { edit: 'moveSlides', slides: ['Slide 3'], where: 'start' },
      { edit: 'setNotes', slide: 'Slide 1', text: 'hidden from this list' },
    )
    const found = differences(before, file.deck),
      at = (place: string): unknown => found.find((d) => d.place === place)
    expect(at('Slide 3/Table 2/B2')).toEqual({ place: 'Slide 3/Table 2/B2', textBefore: '120', textAfter: '121' })
    expect([at('Slide 1/Chart 6'), at('Slide 2/Title 1')]).toEqual([
      { place: 'Slide 1/Chart 6', textAfter: 'Looks different' },
      { place: 'Slide 2/Title 1', textAfter: 'Looks different' },
    ])
    expect(at('the order of the slides')).toEqual({
      place: 'the order of the slides',
      textBefore: 'Slide 1, Slide 2, Slide 3',
      textAfter: 'Slide 3, Slide 1, Slide 2',
    })
    expect(JSON.stringify(found)).not.toContain('hidden from')
    expect(found).toHaveLength(5)
  })
})
