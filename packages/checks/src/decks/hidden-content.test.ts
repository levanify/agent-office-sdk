import { describe, expect, it } from 'vitest'
import { isRefusal, type Role } from '@office/core'
import type { Cut } from '@office/draw'
import { changeFor, openSnapshot, read, readDeck, saveSnapshot, searchEntries, snapshotFor, writeDeck, type DeckReader } from '@office/deck'
import { asFile, filled, partsWith, TryDeck, type LinkedNumber } from './try-deck.ts'
import { slideText, withSlide } from './known-decks.ts'

const start = filled().save(), secret = 'qxsecretzv', linked: LinkedNumber = { number: 48.2, shown: '48.2', mark: 'q|one' }
const odd = (change: (xml: string) => string, slide = 1, from = start): TryDeck => {
  const bytes = asFile(new TryDeck(from).deck), changed = withSlide(bytes, slide, change)
  expect(slideText(changed, slide)).not.toBe(slideText(bytes, slide))
  return new TryDeck(saveSnapshot(readDeck(changed).deck), { linked })
}
const hides = (xml: string): string => xml.replace(/(<p:cNvPr id="\d+" name="Title 1")/, '$1 hidden="1"')
const copies = (deck: DeckReader, role: Role = 'viewer'): readonly Uint8Array[] => [snapshotFor(deck, role), writeDeck(deck, { copy: 'clean' }).bytes]
const holds = (deck: DeckReader, text: string, role: Role = 'viewer'): readonly boolean[] => copies(deck, role).map((bytes) => partsWith(bytes, text).length > 0)
const pictureIn = (deck: DeckReader): string => deck.paths.flatMap((path) => { const part = deck.part(path); return part?.content.kind === 'bytes' && part.type.startsWith('image/') ? [Buffer.from(part.content.bytes).toString('base64')] : [] }).join()
const box = (id: number, text: string, { x = 0, more = '' }: { readonly x?: number; readonly more?: string } = {}): string => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"${more}/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const group = (id: number, inside: string, more = ''): string => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"${more}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="635000"/></a:xfrm></p:grpSpPr>${inside}</p:grpSp>`
const adds = (shapes: string) => (xml: string): string => xml.replace('</p:spTree>', `${shapes}</p:spTree>`)
const moves = (id: number) => (xml: string): string => xml.replace(/(<p:clrMapOvr>[\s\S]*?<\/p:clrMapOvr>)/, `$1<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:animMotion><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cBhvr></p:animMotion></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`)

describe('a picture that was cut, for a viewer', () => {
  const cutWith = (crop: string, fill = '<a:fillRect/>') => {
    const file = odd((xml) => xml.replace(/<a:stretch>[\s\S]*?<\/a:stretch>/, `${crop}<a:stretch>${fill}</a:stretch>`), 2), cuts: Cut[] = []
    const bytes = snapshotFor(file.deck, 'viewer', (_given, cut) => { cuts.push(cut); return undefined }), picture = pictureIn(file.deck)
    const viewer = openSnapshot(bytes), kept = pictureIn(viewer) === picture
    return { cuts, kept }
  }
  it('P08 reads both ways in which Office writes a part of a picture', () => {
    for (const half of ['50%', '50000', '50.0%', ' 50% ']) expect([half, cutWith(`<a:srcRect l="${half}"/>`)]).toEqual([half, { cuts: [{ left: 0.5, top: 0, right: 0, bottom: 0 }], kept: false }])
    expect(cutWith('<a:srcRect l="0%"/>')).toEqual(cutWith('<a:srcRect/>'))
  })
  it('P08 keeps the whole picture away when the cut cannot be understood', () => {
    for (const half of ['half', '5O%', '50 %%', '1e4x', '']) expect([half, cutWith(`<a:srcRect l="${half}"/>`)]).toEqual([half, { cuts: [], kept: false }])
  })
  it('P08 cuts away what a picture loses because it is stretched beyond its shape', () => {
    expect(cutWith('', '<a:fillRect l="-100000"/>')).toEqual({ cuts: [{ left: 0.5, top: 0, right: 0, bottom: 0 }], kept: false })
    expect(cutWith('<a:srcRect r="50%"/>', '<a:fillRect t="-100%"/>')).toEqual({ cuts: [{ left: 0, top: 0.5, right: 0.5, bottom: 0 }], kept: false })
  })
})
describe('what is hidden, for a viewer', () => {
  const said = (file: TryDeck, role: Role): string => { const part = read(file.deck, { what: 'trace', place: undefined, after: undefined, limit: 1_000, role }); return isRefusal(part) ? part.message : JSON.stringify(part) }
  const places: Readonly<Record<string, (xml: string) => string>> = {
    'a hidden shape': adds(box(70, secret, { more: ' hidden="1"' })), 'a hidden shape in a group': adds(group(71, box(70, secret, { more: ' hidden="true"' }))), 'a shape in a hidden group': adds(group(71, box(70, secret), ' hidden="1"')),
    'a shape beside the slide': adds(box(70, secret, { x: 90_000_000 })), 'a shape beside the slide, in a group': adds(group(71, box(70, secret, { x: -9_000_000 }))),
    'a tag': (xml) => xml.replace('</p:cSld>', `<p:custDataLst><p:tags r:id="rId99"/></p:custDataLst><p:extLst><p:ext uri="{00000000-0000-4000-8000-000000000001}"><x:y xmlns:x="urn:x">${secret}</x:y></p:ext></p:extLst></p:cSld>`),
  }
  for (const [name, change] of Object.entries(places)) it(`P11 gives a viewer nothing of ${name}`, () => {
    const file = odd(change)
    expect([partsWith(file.save(), secret).length > 0, ...holds(file.deck, secret)]).toEqual([true, false, false])
    expect(searchEntries(file.deck).filter((e) => e.role !== 'editor' && JSON.stringify(e).includes(secret))).toEqual([])
  })
  const shot = '<p:pic><p:nvPicPr><p:cNvPr id="81" name="Shot"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
  const drawnOtherwise: Readonly<Record<string, string>> = {
    'an embedded object': `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="80" name="Object 80"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Sheet" progId="Excel.Sheet.8"><p:embed/>${shot}</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`,
    'a drawing of which we show the second form': `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:z="urn:z" Requires="z">${box(80, 'New form')}</mc:Choice><mc:Fallback>${shot}</mc:Fallback></mc:AlternateContent>`,
    'ink that a viewer does not get': '<p:contentPart r:id="rId99"><p:nvContentPartPr><p:cNvPr id="80" name="Ink 80"/><p:cNvContentPartPr/><p:nvPr/></p:nvContentPartPr></p:contentPart>',
  }
  for (const [name, shape] of Object.entries(drawnOtherwise)) it(`P11 tells a viewer the same about ${name} as the copy that he follows along with`, () => {
    const { deck } = odd(adds(shape)), tells = (of: DeckReader): unknown => { const part = read(of, { what: 'content', place: undefined, after: undefined, limit: 1_000, role: 'viewer' }); return isRefusal(part) ? part.message : part.text }
    expect(tells(deck)).toEqual(tells(openSnapshot(snapshotFor(deck, 'viewer'))))
  })
  it('P11 gives a viewer nothing of a cell that a merged one covers', () => {
    const file = odd((xml) => xml.replace(/<a:tc>([\s\S]*?)<\/a:tc><a:tc>([\s\S]*?)<\/a:tc>/, (_all, one: string, two: string) => `<a:tc gridSpan="2">${one}</a:tc><a:tc hMerge="1">${two.replace(/<a:t>[^<]*<\/a:t>/, `<a:t>${secret}</a:t>`)}</a:tc>`), 2)
    expect([partsWith(file.save(), secret).length > 0, ...holds(file.deck, secret)]).toEqual([true, false, false])
  })
  it('P11 keeps a shape beside the slide that an animation brings in, and one whose text reaches the slide', () => {
    expect(holds(odd((xml) => moves(70)(adds(box(70, 'flies', { x: -2_000_000 }))(xml))).deck, 'flies')).toEqual([true, true])
    expect(holds(odd(adds(box(70, 'reaches the slide', { x: -1_300_000 }).replace('wrap="square"', 'wrap="none"'))).deck, 'reaches the slide')).toEqual([true, true])
  })
  it('P11 gives nobody the source, the link or the comment of a place that they may not see', () => {
    const file = odd(hides)
    file.does({ edit: 'setNotes', slide: 'Slide 1', text: 'PRIVATE' }, { edit: 'citeSource', at: 'Slide 1/Notes', web: 'https://example.com/private', quote: 'PRIVATE', note: 'confidential' }, { edit: 'citeSource', at: 'Slide 1/Title 1', web: 'https://example.com/hidden', quote: 'veiled' })
    file.does({ edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: '12%' }, artifact: 'a_77', address: 'Model!Q99' }, { edit: 'addComment', at: 'Slide 1/Title 1', text: 'covert' }, { edit: 'addComment', at: 'Slide 2/Title 1', text: 'overt' })
    for (const word of ['PRIVATE', 'confidential', 'veiled', 'a_77', 'Model!Q99', 'covert', 'Really?']) expect([word, partsWith(file.save(), word).length > 0, ...holds(file.deck, word), ...holds(file.deck, word, 'commenter')]).toEqual([word, true, false, false, false, false])
    expect([partsWith(snapshotFor(file.deck, 'commenter'), 'overt').length > 0, partsWith(snapshotFor(file.deck, 'viewer'), 'overt').length > 0]).toEqual([true, false])
    expect(/PRIVATE|veiled|48\.2/.test(said(file, 'viewer'))).toBe(false)
    expect(searchEntries(file.deck).filter((e) => e.role !== 'editor' && e.text.includes('covert'))).toEqual([])
  })
})
describe('what a live change shows a viewer', () => {
  const seen = (file: TryDeck, change: ReturnType<TryDeck['does']>, role: Role = 'viewer'): string => JSON.stringify(changeFor(change, role, file.deck))
  it('P11 sends nothing of a hidden shape that is changed and then deleted in one request', () => {
    const file = odd(hides), change = file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: secret }, { edit: 'deleteShapes', shapes: ['Slide 1/Title 1'] })
    expect(seen(file, change)).not.toContain(secret)
  })
  it('P11 sends what became of a shape, and nothing of what it said in between', () => {
    const file = new TryDeck(start), change = file.does({ edit: 'setText', at: 'Slide 1/Title 1', text: 'Open' }, { edit: 'deleteShapes', shapes: ['Slide 1/Title 1'] })
    expect([seen(file, change).includes('Open'), seen(file, change).includes('removeShape')]).toEqual([false, true])
  })
  it('P11 sends nothing of a hidden shape that an undo or a redo brings back', () => {
    const hidden = adds(group(71, box(70, secret, { more: ' hidden="1"' })))
    for (const change of [hidden, (xml: string) => moves(71)(hidden(xml))]) {
      const file = odd(change), gone = file.does({ edit: 'deleteShapes', shapes: ['Slide 1/Group 71'] }), back = file.shared.accept(gone.undo, undefined, {}, 'undo')
      if ('refusal' in back) throw new Error(back.refusal.message)
      expect(partsWith(file.save(), secret).length > 0).toBe(true)
      expect([seen(file, gone), seen(file, back)].map((s) => s.includes(secret))).toEqual([false, false])
    }
  })
  it('P11 sends nothing of a shape that is put beside the slide, or changed there', () => {
    const file = odd(adds(box(70, 'x', { x: 90_000_000 }))), change = file.does({ edit: 'setText', at: 'Slide 1/Box 70', text: secret })
    expect(seen(file, change)).toContain('"edits":[]')
    expect(seen(file, file.does({ edit: 'setPosition', shapes: ['Slide 1/Title 1'], x: 5_000 }))).toContain('removeShape')
  })
  it('P11 sends no source, link or comment of a place that is not shown', () => {
    const file = odd(hides), change = file.does({ edit: 'setNotes', slide: 'Slide 1', text: 'PRIVATE' }, { edit: 'citeSource', at: 'Slide 1/Notes', web: 'https://example.com/private', quote: 'PRIVATE' }, { edit: 'citeSource', at: 'Slide 1/Title 1', web: 'https://example.com/hidden', quote: 'veiled' }, { edit: 'citeSource', at: 'Slide 2/Title 1', web: 'https://example.com/open', quote: 'plain' })
    expect([seen(file, change), seen(file, change, 'commenter')].map((s) => [s.includes('PRIVATE'), s.includes('veiled'), s.includes('plain')])).toEqual([[false, false, true], [false, false, true]])
    const comment = file.does({ edit: 'addComment', at: 'Slide 1/Title 1', text: 'covert' }), { id } = file.deck.margin.comments.find((c) => c.text === 'covert') ?? { id: '' }
    const talk = file.does({ edit: 'replyToComment', comment: id, text: 'covered' }), open = file.does({ edit: 'addComment', at: 'Slide 2/Title 1', text: 'overt' })
    expect([comment, talk, open].map((c) => /covert|covered|overt/.test(seen(file, c, 'commenter')))).toEqual([false, false, true])
  })
})
