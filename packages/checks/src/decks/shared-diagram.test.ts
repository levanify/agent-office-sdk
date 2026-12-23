import { isRefusal } from '@office/core'
import { openSnapshot, read, snapshotFor, type DeckReader } from '@office/deck'
import { at, childrenOf, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { asFile, reopened, TryDeck } from './try-deck.ts'

const nodes = [
  { id: 1, parent: null, text: 'Board' },
  { id: 2, parent: 1, text: 'West' },
]
function drawn() {
  const deck = new TryDeck()
  deck.does({ edit: 'addSlide', layout: 'Blank', where: 'end' })
  deck.does({
    edit: 'setDiagram',
    action: 'create',
    slide: 'Slide 1',
    name: 'Team',
    layout: 'down',
    position: { x: 10, y: 30, width: 640, height: 360 },
    nodes,
  })
  return deck.deck
}
const shared = (deck: DeckReader) => openSnapshot(snapshotFor(deck, 'viewer'))
function seen(deck: DeckReader) {
  const result = read(deck, {
    role: 'viewer',
    what: 'content',
    place: 'Slide 1/Team',
    after: undefined,
    limit: 100,
  })
  return isRefusal(result) ? result : result.text
}
it('D08 gives a viewer the words and order of a diagram, just after it is drawn and after saving [cap:SL-26]', () => {
  for (const deck of [drawn(), reopened(drawn())])
    expect(seen(shared(deck))).toMatchObject([{ text: 'Board\nWest', diagram: { layout: 'down', nodes } }])
})
it('D08 saves the diagram of a viewer with the identities that PowerPoint requires on every point and link [cap:SL-26]', () => {
  const pack = OfficePackage.open(asFile(shared(drawn()))),
    data = pack.xml(pack.paths.find((path) => path.startsWith('ppt/diagrams/data')) ?? ''),
    points = childrenOf(at(data, 'dgm:ptLst'), 'dgm:pt').map((e) => e.attributes['modelId']),
    links = childrenOf(at(data, 'dgm:cxnLst'), 'dgm:cxn')
  expect(points.length).toBeGreaterThan(nodes.length)
  expect(new Set(points)).toHaveProperty('size', points.length)
  expect(links.length).toBeGreaterThan(0)
  for (const { attributes } of links) {
    expect(attributes['modelId']).toBeDefined()
    expect(points).toContain(attributes['srcId'])
    expect(points).toContain(attributes['destId'])
  }
})
