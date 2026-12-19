import { createRoot } from 'react-dom/client'
import { fontsAsNeeded } from '@office/draw'
import { doc, readDocument, saveSnapshot, type Doc, type DocReader } from '@office/doc'
import { DocumentEditor } from '@office/doc/editor'
import { trackedDocument } from '../documents/tracked-document.ts'
import { PageHost } from '../sheet-editor/page-host.ts'
import { longDocument, sampleWithComment } from './made-documents.ts'
import { screenPlace } from './places-on-screen.ts'

const bytesOf = async (path: string): Promise<Uint8Array> => new Uint8Array(await (await fetch(path)).arrayBuffer())
const fonts = await fontsAsNeeded((file) => bytesOf(`/fonts/${file}`))
await fonts.wantFor([{ key: { family: 'Arial', bold: false, italic: false }, letters: 'a' }])
let count = 0
async function snapshotOf(what: string): Promise<Uint8Array> {
  if (what === 'empty') return doc.empty('Plan')
  if (what === 'small') return sampleWithComment()
  if (what === 'tracked') return trackedDocument()
  if (what === 'long') return longDocument(125)
  return saveSnapshot(readDocument(await bytesOf(what.startsWith('reference/') ? `/${what.split('/').map(encodeURIComponent).join('/')}` : `/file/${encodeURIComponent(what)}`), 'File').doc)
}
const textOf = (reader: DocReader): readonly string[] => reader.paragraphs.map((p) => reader.inline(p).text)
const idOf = (reader: DocReader, paragraph: number): string => reader.paragraphs[paragraph - 1]?.attributes['k'] ?? ''
function show(snapshot: Uint8Array, place?: string): void {
  const element = document.getElementById('root')
  if (element === null) throw new Error('The page has no root')
  const root = createRoot(element), host = new PageHost<DocReader, Doc>(doc, snapshot, `a_${++count}`)
  root.render(<DocumentEditor host={host} fonts={fonts} {...(place === undefined ? {} : { place })} />)
  const close = (): void => { root.unmount(); Object.assign(globalThis, { host: undefined, close: undefined, texts: undefined, spot: undefined, idOf: undefined }) }
  Object.assign(globalThis, {
    host, close, texts: () => textOf(host.server()), mine: () => textOf(host.view().reader), idOf: (paragraph: number) => idOf(host.view().reader, paragraph), openAgain: (at?: string) => { const saved = host.saved(); close(); show(saved, at) },
    spot: (paragraph: number, offset: number, zoom: number) => screenPlace(host.view().reader, fonts, idOf(host.view().reader, paragraph), offset, zoom),
  })
}
const open = async (what: string, place?: string): Promise<void> => { show(await snapshotOf(what), place) }
Object.assign(globalThis, { openFixture: open, ready: true })
