import { openSnapshot as openDeck, readDeck, snapshotFor as deckFor, writeDeck } from '@office/deck'
import { openSnapshot as openDocument, readDocument, snapshotFor as documentFor, writeDocument } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { chartIn, inXml, type ChartAtWork } from './uploaded-chart.ts'

const secrets = /Hidden name|Hidden label|7771/g
const shown = {
  kind: 'funnel',
  title: 'Sold',
  data: { labels: ['a', 'b'], series: [{ name: 'Sales', values: [4, 3] }] },
}
const hiddenData = `<cx:data id="1"><cx:strDim type="cat"><cx:f>Sheet1!$D$2:$D$2</cx:f><cx:lvl ptCount="1"><cx:pt idx="0">Hidden label</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:f>Sheet1!$C$2:$C$2</cx:f><cx:lvl ptCount="1" formatCode="General"><cx:pt idx="0">7771</cx:pt></cx:lvl></cx:numDim></cx:data>`
const hiddenSeries = (said: string): string =>
  `<cx:series layoutId="funnel" hidden="${said}" formatIdx="1"><cx:tx><cx:txData><cx:f>Sheet1!$C$1</cx:f><cx:v>Hidden name</cx:v></cx:txData></cx:tx><cx:dataId val="1"/></cx:series>`
const line = (owner: number): string =>
  `<cx:series layoutId="paretoLine" ownerIdx="${owner}" formatIdx="${owner + 2}"/>`
const withHidden = (work: ChartAtWork, said = '1'): ChartAtWork =>
  work.altered(
    inXml((text) =>
      text
        .replace('</cx:chartData>', `${hiddenData}</cx:chartData>`)
        .replace('<cx:plotAreaRegion>', `<cx:plotAreaRegion>${hiddenSeries(said)}`)
        .replace('</cx:plotAreaRegion>', `${line(0)}${line(1)}</cx:plotAreaRegion>`),
    ),
  )
function textsIn(bytes: Uint8Array): string {
  const pack = OfficePackage.open(bytes)
  return pack.paths
    .map((path) => (path.endsWith('.xlsx') ? textsIn(pack.bytes(path) ?? new Uint8Array()) : (pack.text(path) ?? '')))
    .join('\n')
}
const found = (bytes: Uint8Array): readonly string[] => [...new Set(textsIn(bytes).match(secrets) ?? [])]
const deckIn = (work: ChartAtWork) => readDeck(work.file()).deck
const documentIn = (work: ChartAtWork) => readDocument(work.file(), 'Charts').doc

describe('series that the author has hidden in a newer chart', () => {
  it.each(['1', 'true'])('P11 leaves a series with hidden="%s" out of the clean copy of a deck [cap:SH-55]', (said) => {
    const work = withHidden(chartIn.deck(shown), said)
    expect(found(work.file())).toHaveLength(3)
    const clean = writeDeck(deckIn(work), { copy: 'clean' }).bytes
    expect(found(clean)).toEqual([])
    expect(textsIn(clean)).toContain('Sales')
  })
  it.each(['1', 'true'])(
    'P11 leaves a series with hidden="%s" out of the clean copy of a document, which the beta gives out [cap:SH-55]',
    (said) => {
      const work = withHidden(chartIn.text(shown), said)
      expect(found(work.file())).toHaveLength(3)
      const clean = writeDocument(documentIn(work), { copy: 'clean' }).bytes
      expect(found(clean)).toEqual([])
      expect(textsIn(clean)).toContain('Sales')
    },
  )
  it.each(['viewer', 'commenter'] as const)('P11 sends no hidden series of a deck to a %s [cap:SH-55]', (role) => {
    const seen = openDeck(deckFor(deckIn(withHidden(chartIn.deck(shown))), role)),
      bytes = writeDeck(seen, { copy: 'full' }).bytes
    expect(found(bytes)).toEqual([])
    expect(textsIn(bytes)).toContain('Sales')
  })
  it.each(['viewer', 'commenter'] as const)('P11 sends no hidden series of a document to a %s [cap:SH-55]', (role) => {
    const seen = openDocument(documentFor(documentIn(withHidden(chartIn.text(shown))), role)),
      bytes = writeDocument(seen, { copy: 'full' }).bytes
    expect(found(bytes)).toEqual([])
    expect(textsIn(bytes)).toContain('Sales')
  })
  it('P11 leaves the line of a hidden series out too, and leads the other line to its series [cap:SH-55]', () => {
    const clean = writeDeck(deckIn(withHidden(chartIn.deck(shown))), { copy: 'clean' }).bytes
    expect(textsIn(clean).match(/<cx:series layoutId="paretoLine"[^>]*>/g)).toEqual([
      '<cx:series layoutId="paretoLine" ownerIdx="0" formatIdx="3"/>',
    ])
  })
  it('P11 gives out no data when every series is hidden [cap:SH-55]', () => {
    const work = withHidden(chartIn.deck(shown)).altered(
        inXml((text) =>
          text.replace('<cx:series layoutId="funnel" uniqueId', '<cx:series layoutId="funnel" hidden="1" uniqueId'),
        ),
      ),
      text = textsIn(writeDeck(deckIn(work), { copy: 'clean' }).bytes)
    expect(text).toContain('<cx:chartSpace')
    expect(text).not.toMatch(/<cx:series|<cx:pt |Sales/)
  })
})
