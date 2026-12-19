import { describe, expect, it } from 'vitest'
import { readDeck, saveSnapshot } from '@office/deck'
import { FaultsSince } from './chain-rules.ts'
import { withSlide } from './known-decks.ts'
import { asFile, changedFile, filled, TryDeck, type Asked } from './try-deck.ts'

const healthy = asFile(filled().deck), opened = (bytes: Uint8Array): TryDeck => new TryDeck(saveSnapshot(readDeck(bytes).deck))
const axisLost = changedFile(healthy, (path, xml) => (/charts\/[^/]+\.xml$/.test(path) ? xml.replace(/<c:axId val="\d+"\/><\/c:barChart>/, '<c:axId val="999"/></c:barChart>') : xml))
const numberTwice = withSlide(healthy, 3, (xml) => { const title = /<p:cNvPr id="(\d+)" name="Title 1"/.exec(xml)?.[1] ?? ''; return xml.replace(/<p:cNvPr id="\d+" name="TextBox 4"/, `<p:cNvPr id="${title}" name="TextBox 4"`) })
const places: readonly (readonly [string, Uint8Array, Asked])[] = [
  ['a chart that is copied', axisLost, { edit: 'copyShapes', shapes: ['Slide 3/Chart 6'], to: 'Slide 1' }],
  ['a chart on a slide that is copied', axisLost, { edit: 'duplicateSlide', slide: 'Slide 3' }],
  ['a slide that is copied', numberTwice, { edit: 'duplicateSlide', slide: 'Slide 3' }],
  ['a slide that gets another place', numberTwice, { edit: 'deleteSlides', slides: ['Slide 1'] }],
]
describe('the faults that an edit has made', () => {
  it.each(places)('D06 does not blame it for what was wrong before in %s', (_name, bytes, asked) => {
    const file = opened(bytes), since = new FaultsSince(file.deck), slides = file.deck.slides
    expect(new FaultsSince(opened(healthy).deck).in(file.deck)).not.toEqual([])
    since.follow(asked, file.does(asked), slides, file.deck.slides)
    expect(since.in(file.deck)).toEqual([])
  })
  it('D06 blames it for the same fault in a part that is no copy', () => {
    const file = opened(axisLost), since = new FaultsSince(file.deck)
    file.does({ edit: 'copyShapes', shapes: ['Slide 3/Chart 6'], to: 'Slide 1' })
    expect(since.in(file.deck).join()).toContain('The axis 999 is not there')
  })
  it('D06 counts a shape that Office wrote in two forms as one', () => {
    const form = (name: string): string => `<p:sp><p:nvSpPr><p:cNvPr id="80" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>`
    const both = withSlide(healthy, 1, (xml) => xml.replace('</p:spTree>', `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">${form('New')}</mc:Choice><mc:Fallback>${form('Old')}</mc:Fallback></mc:AlternateContent></p:spTree>`))
    expect(new FaultsSince(opened(healthy).deck).in(opened(both).deck).filter((fault) => fault.includes('the number'))).toEqual([])
  })
})
