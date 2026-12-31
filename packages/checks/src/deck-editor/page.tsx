import { Activity } from 'react'
import { Effect } from 'effect'
import { createRoot } from 'react-dom/client'
import { fontsAsNeeded } from '@office/draw'
import { deck, notesOf, readDeck, saveSnapshot, type Deck, type DeckReader } from '@office/deck'
import { DeckEditor, PresentationSession } from '@office/deck/editor'
import { PageHost } from '../sheet-editor/page-host.ts'
import { shapesSaid } from './said-slides.ts'
import { linkedDeck, longDeck, smallDeck } from './made-decks.ts'

const bytesOf = async (path: string): Promise<Uint8Array> => new Uint8Array(await (await fetch(path)).arrayBuffer())
const fonts = await fontsAsNeeded((file) => bytesOf(`/fonts/${file}`))
await fonts.wantFor([{ key: { family: 'Liberation Sans', bold: false, italic: false }, letters: 'a' }])
let count = 0
async function snapshotOf(what: string): Promise<Uint8Array> {
  if (what === 'empty') return deck.empty('Plan')
  if (what === 'small') return smallDeck()
  if (what === 'linked') return linkedDeck()
  if (what === 'long') return longDeck(150)
  return saveSnapshot(
    readDeck(
      await bytesOf(
        what.startsWith('reference/')
          ? `/${what.split('/').map(encodeURIComponent).join('/')}`
          : `/file/${encodeURIComponent(what)}`,
      ),
      'File',
    ).deck,
  )
}
function show(snapshot: Uint8Array, place?: string): void {
  const element = document.getElementById('root')
  if (element === null) throw new Error('The page has no root')
  const root = createRoot(element),
    host = new PageHost<DeckReader, Deck>(deck, snapshot, `a_${++count}`)
  let sent = false
  const presentation = new PresentationSession({
    write: (command) =>
      Effect.sync(() => {
        if (command.action === 'start') sent = false
        if (command.action === 'report') sent = true
        return { session: 'demo' }
      }),
    poll: (session) => Effect.sync(() => ({ session, sequence: 2, ...(sent ? {} : { pending: { action: 'black' } }) })),
  })
  const tab = (shown: boolean): void => {
    root.render(
      <Activity mode={shown ? 'visible' : 'hidden'}>
        <DeckEditor presentation={presentation} host={host} fonts={fonts} {...(place === undefined ? {} : { place })} />
      </Activity>,
    )
  }
  tab(true)
  const close = (): void => {
    root.unmount()
    Object.assign(globalThis, { host: undefined, close: undefined, said: undefined })
  }
  Object.assign(globalThis, {
    host,
    close,
    tab,
    notes: (slide: number) => {
      const deck = host.server(),
        entry = deck.slides[slide - 1]
      return entry === undefined ? undefined : notesOf(deck, entry.path)
    },
    said: (slide: number) => shapesSaid(host.server(), slide),
    local: (slide: number) => shapesSaid(host.view().reader, slide),
    openAgain: (at?: string) => {
      const saved = host.saved()
      close()
      show(saved, at)
    },
  })
}
const open = async (what: string, place?: string): Promise<void> => {
  show(await snapshotOf(what), place)
}
Object.assign(globalThis, { openFixture: open, ready: true })
