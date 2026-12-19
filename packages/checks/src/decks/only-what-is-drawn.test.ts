import { describe, expect, it } from 'vitest'
import { checkPackage, OfficePackage } from '@office/ooxml'
import { changeFor, openSnapshot, readDeck, saveSnapshot, snapshotFor, writeDeck, type DeckReader } from '@office/deck'
import { asFile, changedFile, filled, partsWith, TryDeck, type Asked } from './try-deck.ts'

const start = asFile(filled().deck), secret = 'qxsecretzv'
type Change = (path: string, text: string) => string
const inPart = (pattern: RegExp, from: RegExp | string, to: string): Change => { let done = false; return (path, text) => { if (done || !pattern.test(path)) return text; const next = text.replace(from, to); done = next !== text; return next } }
const opened = (change: Change, added?: ReadonlyMap<string, string>): DeckReader => readDeck(changedFile(start, change, added)).deck
const onFirst = (from: RegExp | string, to: string): Change => inPart(/slides\/slide[^/]*\.xml$/, from, to)
const run = (look: string): string => `<a:r><a:rPr lang="en-US">${look}</a:rPr><a:t>${secret}</a:t></a:r></a:p>`, clear = '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill>'
const box = (inside: string): string => `<p:sp><p:nvSpPr><p:cNvPr id="88" name="Box 88"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${inside}</a:t></a:r></a:p></p:txBody></p:sp>`
const moved = (extra: string): string => `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2" dur="1"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${extra}"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>`
const unknown = (inside: string): string => `<p:extLst><p:ext uri="{00000000-0000-4000-8000-000000000001}"><x:y xmlns:x="urn:x">${inside}</x:y></p:ext></p:extLst>`

const attacks: Readonly<Record<string, Change>> = {
  'text without a fill': onFirst('</a:p>', run('<a:noFill/>')),
  'text that is wholly transparent': onFirst('</a:p>', run(clear)),
  'text that a list of styles makes transparent': onFirst(/<a:lstStyle\/><a:p>/, `<a:lstStyle><a:lvl1pPr><a:defRPr>${clear}</a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>${secret}</a:t></a:r>`),
  'the text that waits in a place of a layout': inPart(/slideLayouts\/slideLayout\d+\.xml$/, /<a:t>[^<]*<\/a:t>/, `<a:t>${secret}</a:t>`),
  'the text that waits in a place of a master': inPart(/slideMasters\/slideMaster\d+\.xml$/, /<a:t>[^<]*<\/a:t>/, `<a:t>${secret}</a:t>`),
  'a description with a path': onFirst(/descr="[^"]*"/, `descr="C:\\\\${secret}\\\\deal.xlsx"`),
  'a name that is an address': onFirst('name="Title 1"', `name="https://host/${secret}"`),
  'the name of a slide': onFirst('<p:cSld>', `<p:cSld name="${secret}">`),
  'a comment in the XML': onFirst('<p:cSld>', `<!-- ${secret} --><p:cSld>`),
  'an element that nobody knows': onFirst('</p:spTree>', `</p:spTree>${unknown(secret)}`),
  'an attribute that nobody knows': onFirst('<p:cSld>', `<p:cSld xmlns:x="urn:x" x:y="${secret}">`),
  'words in an animation': onFirst('</p:sld>', moved(secret)),
  'the branch of two that is not drawn': onFirst('</p:spTree>', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:z="urn:z" Requires="z">${box(secret)}</mc:Choice><mc:Fallback>${box('drawn')}</mc:Fallback></mc:AlternateContent></p:spTree>`),
  'the fallback of a branch that is drawn': onFirst('</p:spTree>', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">${box('drawn')}</mc:Choice><mc:Fallback>${box(secret)}</mc:Fallback></mc:AlternateContent></p:spTree>`),
  'the name of a theme': inPart(/theme\/theme\d+\.xml$/, /(<a:theme [^>]*?)name="[^"]*"/, `$1name="${secret}"`),
  'the name of a colour scheme': inPart(/theme\/theme\d+\.xml$/, /<a:clrScheme name="[^"]*"/, `<a:clrScheme name="${secret}"`),
  'the name of a table style': inPart(/tableStyles\.xml$/, /styleName="[^"]*"/, `styleName="${secret}"`),
  'an extension of the presentation': inPart(/ppt\/presentation\.xml$/, '</p:presentation>', `${unknown(secret)}</p:presentation>`),
  'a show of chosen slides': inPart(/ppt\/presentation\.xml$/, /(<p:notesSz[^>]*\/>)/, `$1<p:custShowLst><p:custShow name="${secret}" id="0"><p:sldLst/></p:custShow></p:custShowLst>`),
  'the sheet that a chart reads': inPart(/charts\/[^/]+\.xml$/, /<c:f>[^<]*!/, `<c:f>${secret}!`),
  'an extension of a chart': inPart(/charts\/[^/]+\.xml$/, '</c:chartSpace>', `<c:extLst><c:ext uri="{00000000-0000-4000-8000-000000000001}"><x:y xmlns:x="urn:x">${secret}</x:y></c:ext></c:extLst></c:chartSpace>`),
  'who made the file': inPart(/docProps\/core\.xml$/, '</cp:coreProperties>', `<cp:lastModifiedBy>${secret}</cp:lastModifiedBy></cp:coreProperties>`),
}
describe('a copy for a viewer has only what is drawn', () => {
  for (const [name, change] of Object.entries(attacks)) it(`P11 holds nothing of ${name}`, () => {
    const deck = opened(change), file = writeDeck(deck, { copy: 'clean' }).bytes
    expect([name, partsWith(saveSnapshot(deck), secret).length > 0, partsWith(snapshotFor(deck, 'viewer'), secret), partsWith(file, secret)]).toEqual([name, name !== 'a comment in the XML' && name !== 'an attribute that nobody knows' ? true : partsWith(saveSnapshot(deck), secret).length > 0, [], []])
    expect(checkPackage(OfficePackage.open(file))).toEqual([])
    expect(readDeck(file).deck.slides.length).toBe(deck.slides.length)
  })
  it('P11 has the layouts and masters that slides use, and no others', () => {
    const { deck } = filled(), viewer = openSnapshot(snapshotFor(deck, 'viewer')), kinds = (d: DeckReader): number => d.paths.filter((p) => /slideLayouts\/[^/]+\.xml$/.test(p)).length
    expect([kinds(deck) > 4, kinds(viewer)]).toEqual([true, new Set(deck.slides.map((s) => deck.related(s.path, 'slideLayout'))).size])
  })
  it('P11 sends a live change as the difference between what a viewer had and has', () => {
    const file = new TryDeck(saveSnapshot(opened(onFirst('</a:p>', run('<a:noFill/>'))))), told = (...edits: readonly Asked[]): string => JSON.stringify(changeFor(file.does(...edits), 'viewer', file.deck))
    const moved = told({ edit: 'setPosition', shapes: ['Slide 1/Title 1'], x: 40 }), said = told({ edit: 'setText', at: 'Slide 1/Title 1', part: { find: 'Revenue' }, text: 'Profit' })
    expect([moved.includes('"position"'), moved.includes('"text"'), said.includes('Profit'), [moved, said].some((s) => s.includes(secret))]).toEqual([true, false, true, false])
    expect(told({ edit: 'setNotes', slide: 'Slide 1', text: secret })).toContain('"edits":[]')
    expect(told({ edit: 'addPicture', at: 'Slide 1', upload: 'u_logo', description: 'Logo' })).toBe('"open it again"')
  })
})
