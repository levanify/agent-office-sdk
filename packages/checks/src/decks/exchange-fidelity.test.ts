import { notesOf, readDeck, saveSnapshot, shapesOn, type DeckReader } from '@office/deck'
import { checkPackage, OfficePackage, textOfBytes } from '@office/ooxml'
import { expect, it } from 'vitest'
import { slideText, withSlide } from './known-decks.ts'
import { asFile, filled, partsWith, reopened, TryDeck } from './try-deck.ts'

const main = 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  p14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main'
const effects = [
  '<p:transition spd="slow" advClick="0" advTm="4500"><p:push dir="u"/></p:transition>',
  `<mc:AlternateContent xmlns:mc="${main}"><mc:Choice xmlns:p14="${p14}" Requires="p14"><p:transition spd="slow" p14:dur="3250" advTm="900"><p14:vortex dir="r"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow" advTm="900"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>`,
  '<p:transition spd="med"><p:split orient="vert" dir="in"/><p:sndAc><p:endSnd/></p:sndAc></p:transition>',
] as const
const opened = (bytes: Uint8Array): TryDeck => new TryDeck(saveSnapshot(readDeck(bytes).deck))
const plain = (xml: string): string => xml.replace(/ xmlns:\w+="[^"]*"/g, '')
const numberOf = (file: TryDeck, slide: number, name: string): string => {
  const shape = file.shapes(slide).find((s) => s.name === name)
  return /"id":"(\d+)"/.exec(JSON.stringify(shape?.element))?.[1] ?? 'missing'
}
const step = (id: number, shape: string, preset: number, start: string): string =>
  `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id + 1}" presetID="${preset}" presetClass="entr" presetSubtype="0" fill="hold" nodeType="${start}"><p:stCondLst><p:cond delay="250"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="${id + 2}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${shape}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`
function animated(): { readonly file: TryDeck; readonly numbers: Readonly<Record<string, string>> } {
  const file = filled(),
    numbers = Object.fromEntries(
      ['Title 1', 'Group 5', 'TextBox 4', 'Chart 6', 'Oval 2'].map((name) => [name, numberOf(file, 3, name)]),
    ),
    of = (name: string): string => numbers[name] ?? 'missing'
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${step(3, of('Title 1'), 1, 'clickEffect')}${step(6, of('TextBox 4'), 10, 'afterEffect')}${step(9, of('Group 5'), 22, 'withEffect')}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq><p:seq concurrent="1" nextAc="seek"><p:cTn id="20" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${of('Group 5')}"/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst>${step(21, of('Chart 6'), 53, 'clickEffect')}</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="${of('TextBox 4')}" grpId="0"/><p:bldGraphic spid="${of('Chart 6')}" grpId="0"><p:bldAsOne/></p:bldGraphic></p:bldLst></p:timing>`
  const bytes = withSlide(asFile(file.deck), 3, (xml) => xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${timing}`))
  return { file: opened(bytes), numbers }
}
const timingIn = (deck: DeckReader): string => /<p:timing>[^]*<\/p:timing>/.exec(slideText(asFile(deck), 3))?.[0] ?? ''
const steps = (timing: string): readonly string[] =>
  [
    ...timing.matchAll(/presetID="(\d+)"[^>]*nodeType="(\w+)"[^]*?<p:cond delay="(\d+)"\/>[^]*?<p:spTgt spid="(\d+)"/g),
  ].map((m) => m.slice(1).join(' '))

it('D11 F05 keeps every transition and its timing when the title of its slide changes [cap:SL-58]', () => {
  const bytes = effects.reduce(
    (now, effect, i) => withSlide(now, i + 1, (xml) => xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${effect}`)),
    asFile(filled().deck),
  )
  const file = opened(bytes)
  effects.forEach((_, i) => {
    file.does({ edit: 'setText', at: `Slide ${i + 1}/Title 1`, text: `Changed ${i + 1}` })
  })
  const again = asFile(reopened(file.deck))
  effects.forEach((effect, i) => {
    expect(slideText(again, i + 1)).toContain(`Changed ${i + 1}`)
    expect(plain(slideText(again, i + 1))).toContain(plain(effect))
  })
  expect(checkPackage(OfficePackage.open(again))).toEqual([])
})
it('D06 D11 moves and copies a slide together with its transition [cap:SL-58]', () => {
  const file = opened(
    withSlide(asFile(filled().deck), 1, (xml) => xml.replace('</p:clrMapOvr>', `</p:clrMapOvr>${effects[1]}`)),
  )
  file.does({ edit: 'duplicateSlide', slide: 'Slide 1' }, { edit: 'moveSlides', slides: ['Slide 1'], where: 'end' })
  const again = asFile(reopened(file.deck))
  expect([1, 2, 3, 4].map((n) => plain(slideText(again, n)).includes(plain(effects[1])))).toEqual([
    true,
    false,
    false,
    true,
  ])
})
it('D11 removes one animated object and keeps the order, delay and trigger of the others [cap:SL-59]', () => {
  const { file, numbers } = animated(),
    before = timingIn(file.deck),
    of = (name: string): string => numbers[name] ?? 'missing'
  expect(steps(before)).toEqual([
    `1 clickEffect 250 ${of('Title 1')}`,
    `10 afterEffect 250 ${of('TextBox 4')}`,
    `22 withEffect 250 ${of('Group 5')}`,
    `53 clickEffect 250 ${of('Chart 6')}`,
  ])
  const gone = file.does({ edit: 'deleteShapes', shapes: ['Slide 3/TextBox 4'] }),
    after = timingIn(reopened(file.deck))
  expect(steps(after)).toEqual(steps(before).filter((line) => !line.endsWith(` ${of('TextBox 4')}`)))
  expect(after).toContain(`evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${of('Group 5')}"/>`)
  expect(after).toContain(`<p:bldGraphic spid="${of('Chart 6')}"`)
  expect(after).not.toContain(`spid="${of('TextBox 4')}"`)
  expect(checkPackage(OfficePackage.open(asFile(file.deck)))).toEqual([])
  file.shared.takeBack(gone)
  expect(timingIn(file.deck)).toBe(before)
})
it('D11 keeps the animation of a group and its trigger while the group and its members change [cap:SL-59]', () => {
  const { file, numbers } = animated(),
    before = timingIn(file.deck)
  file.does(
    { edit: 'setText', at: 'Slide 3/Title 1', text: 'Other title' },
    { edit: 'setPosition', shapes: ['Slide 3/Group 5'], x: 90 },
    { edit: 'setText', at: 'Slide 3/Oval 2', text: 'Square' },
  )
  const again = reopened(file.deck)
  expect(timingIn(again)).toBe(before)
  const deleted = opened(asFile(again))
  deleted.does({ edit: 'deleteShapes', shapes: ['Slide 3/Group 5'] })
  expect(steps(timingIn(deleted.deck)).map((line) => line.split(' ').at(-1))).toEqual([
    numbers['Title 1'],
    numbers['TextBox 4'],
  ])
  expect(timingIn(deleted.deck)).not.toContain('interactiveSeq')
})
it('D11 keeps multiline notes and their master when the slide changes and the file opens again [cap:SL-57]', () => {
  const file = filled(),
    said = 'First, thank everybody.\n\nThen:\n\tshow the chart & wait <10 seconds>\nEnd.'
  file.does({ edit: 'setNotes', slide: 'Slide 1', text: said }, { edit: 'setNotes', slide: 'Slide 3', text: 'Third' })
  const bytes = asFile(file.deck),
    [path = ''] = partsWith(bytes, 'thank everybody').filter((p) => p.startsWith('ppt/notesSlides/')),
    noteIn = (from: Uint8Array): string => textOfBytes(OfficePackage.open(from).bytes(path) ?? new Uint8Array())
  const next = opened(bytes)
  next.does(
    { edit: 'setText', at: 'Slide 1/Title 1', text: 'Changed' },
    { edit: 'moveSlides', slides: ['Slide 3'], where: 'start' },
  )
  const saved = asFile(next.deck),
    again = readDeck(saved).deck
  expect(again.slides.map((s) => notesOf(again, s.path))).toEqual(['Third', said, ''])
  expect(noteIn(saved)).toBe(noteIn(bytes))
  const master = again.related(again.main, 'notesMaster')
  expect(master).toBeDefined()
  for (const slide of again.slides) {
    const notes = again.related(slide.path, 'notesSlide')
    if (notes !== undefined)
      expect([again.related(notes, 'notesMaster'), again.related(notes, 'slide')]).toEqual([master, slide.path])
  }
})
it('F01 D11 writes diagrams, notes and charts that stay native and editable after they open again [cap:SL-56]', () => {
  const file = filled()
  file.does({
    edit: 'addMekko',
    slide: 'Slide 2',
    name: 'Mix',
    position: { x: 60, y: 300, width: 600, height: 200 },
    mode: 'percent',
    series: ['Base', 'New'],
    columns: [
      { label: 'East', values: [30, 10] },
      { label: 'West', values: [10, 50] },
    ],
  })
  const bytes = asFile(file.deck),
    parts = OfficePackage.open(bytes),
    next = opened(bytes),
    label = next.shapes(2).find((s) => s.name === 'Mix / width 1')
  expect(checkPackage(parts)).toEqual([])
  expect(parts.paths.filter((p) => /^ppt\/embeddings\/.*\.xlsx$/.test(p))).toHaveLength(1)
  next.does(
    { edit: 'setText', at: `Slide 2/${label?.id}`, text: 'North' },
    {
      edit: 'setChartData',
      chart: 'Slide 3/Chart 6',
      data: { labels: ['2030'], series: [{ name: 'New', values: [7] }] },
    },
    { edit: 'setNotes', slide: 'Slide 1', text: 'New words' },
  )
  const again = reopened(next.deck),
    [, second] = again.slides
  expect(shapesOn(again.tree(second?.path ?? '')).find((s) => s.name === 'Mix')?.element.name).toBe('p:grpSp')
  expect(slideText(asFile(again), 2)).toContain('North')
  expect(partsWith(asFile(again), '<c:v>2030</c:v>').some((p) => p.startsWith('ppt/charts/'))).toBe(true)
  expect(notesOf(again, again.slides[0]?.path ?? '')).toBe('New words')
})
