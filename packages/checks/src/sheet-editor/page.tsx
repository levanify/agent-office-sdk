import { createRoot } from 'react-dom/client'
import { loadFonts } from '@office/draw'
import { readWorkbook, saveSnapshot, sheet, type Workbook, type WorkbookReader } from '@office/sheet'
import { SpreadsheetEditor } from '@office/sheet/editor'
import { largeSheet, smallModel } from './made-workbooks.ts'
import { PageHost } from './page-host.ts'

const bytesOf = async (path: string): Promise<Uint8Array> => new Uint8Array(await (await fetch(path)).arrayBuffer())
const fonts = await loadFonts((file) => bytesOf(`/fonts/${file}`), ['Carlito', 'Liberation Sans'])
let count = 0
async function snapshotOf(what: string): Promise<Uint8Array> {
  if (what === 'small') return smallModel()
  if (what === 'large') return largeSheet(10_000, 10)
  return saveSnapshot(readWorkbook(await bytesOf(`/file/${encodeURIComponent(what)}`), { title: 'File', zone: 'UTC' }).book)
}
async function open(what: string): Promise<PageHost<WorkbookReader, Workbook>> {
  const element = document.getElementById('root'), snapshot = await snapshotOf(what)
  if (element === null) throw new Error('The page has no root')
  const root = createRoot(element), host = new PageHost<WorkbookReader, Workbook>(sheet, snapshot, `a_${++count}`)
  root.render(<SpreadsheetEditor host={host} fonts={fonts} />)
  Object.assign(globalThis, { host, close: () => { root.unmount(); Object.assign(globalThis, { host: undefined }) } })
  return host
}
Object.assign(globalThis, { open, ready: true })
