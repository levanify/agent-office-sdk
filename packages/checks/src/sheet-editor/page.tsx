import { createRoot } from 'react-dom/client'
import { loadFonts } from '@office/draw'
import { readWorkbook, saveSnapshot, sheet, type Workbook, type WorkbookReader } from '@office/sheet'
import { SpreadsheetEditor } from '@office/sheet/editor'
import { busySheet, largeSheet, smallModel } from './made-workbooks.ts'
import { PageHost } from './page-host.ts'

const bytesOf = async (path: string): Promise<Uint8Array> => new Uint8Array(await (await fetch(path)).arrayBuffer())
const fonts = await loadFonts((file) => bytesOf(`/fonts/${file}`), ['Carlito', 'Liberation Sans'])
let count = 0
async function snapshotOf(what: string): Promise<Uint8Array> {
  if (what === 'empty') return sheet.empty('Plan')
  if (what === 'small') return smallModel()
  if (what.startsWith('data:')) return bytesOf(what)
  if (what === 'busy') return busySheet(10_000)
  if (what === 'large') return largeSheet(10_000, 10)
  return saveSnapshot(readWorkbook(await bytesOf(`/file/${encodeURIComponent(what)}`), { title: 'File', zone: 'UTC' }).book)
}
function show(snapshot: Uint8Array, place?: string): void {
  const element = document.getElementById('root')
  if (element === null) throw new Error('The page has no root')
  const root = createRoot(element), host = new PageHost<WorkbookReader, Workbook>(sheet, snapshot, `a_${++count}`)
  root.render(<SpreadsheetEditor host={host} fonts={fonts} {...(place === undefined ? {} : { place })} />)
  const close = (): void => { root.unmount(); Object.assign(globalThis, { host: undefined, close: undefined }) }
  Object.assign(globalThis, { host, close, openAgain: (at?: string) => { const saved = host.saved(); close(); show(saved, at) } })
}
const open = async (what: string, place?: string): Promise<void> => { show(await snapshotOf(what), place) }
Object.assign(globalThis, { openFixture: open, ready: true })
