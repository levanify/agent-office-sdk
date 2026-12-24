import type { WrappedPdfiumModule } from '@embedpdf/pdfium'

const scratchBytes = 4096
const keptOpen = 4

interface Opened {
  readonly bytes: Uint8Array
  readonly at: number
  readonly handle: number
}

function memoryOf(module: object): Uint8Array {
  if ('HEAPU8' in module && module.HEAPU8 instanceof Uint8Array) return module.HEAPU8
  throw Error('PDFium started without memory')
}

export type Fonts = ReadonlyMap<string, Uint8Array>

export class Pdfium {
  readonly calls: WrappedPdfiumModule
  readonly fonts: Fonts
  readonly #scratch: number
  #opened: readonly Opened[] = []

  constructor(calls: WrappedPdfiumModule, fonts: Fonts) {
    calls.PDFiumExt_Init()
    this.calls = calls
    this.fonts = fonts
    this.#scratch = calls.pdfium.wasmExports.malloc(scratchBytes)
  }

  document(bytes: Uint8Array): number | undefined {
    const known = this.#opened.find((item) => item.bytes === bytes)
    if (known !== undefined) {
      this.#opened = [known, ...this.#opened.filter((item) => item !== known)]
      return known.handle
    }
    const at = this.#hold(bytes)
    const handle = this.calls.FPDF_LoadMemDocument(at, bytes.length, '')
    if (handle === 0) {
      this.free(at)
      return undefined
    }
    const [first, second, third, ...old] = [{ bytes, at, handle }, ...this.#opened]
    for (const item of old.slice(keptOpen - 3)) this.#close(item)
    this.#opened = [first, second, third, ...old.slice(0, keptOpen - 3)].filter((item) => item !== undefined)
    return handle
  }

  changed(bytes: Uint8Array, change: (handle: number) => boolean): Uint8Array | undefined {
    const { calls } = this
    const at = this.#hold(bytes)
    const handle = calls.FPDF_LoadMemDocument(at, bytes.length, '')
    if (handle === 0) {
      this.free(at)
      return undefined
    }
    const saved = change(handle) ? this.#saved(handle) : undefined
    calls.FPDF_CloseDocument(handle)
    this.free(at)
    return saved
  }

  onPage<T>(handle: number, index: number, run: (page: number) => T): T | undefined {
    const page = this.calls.FPDF_LoadPage(handle, index)
    if (page === 0) return undefined
    const result = run(page)
    this.calls.FPDF_ClosePage(page)
    return result
  }

  withFloats<T>(values: readonly number[], run: (at: number) => T): T {
    const at = this.calls.pdfium.wasmExports.malloc(values.length * 4)
    const view = this.#view()
    for (const [i, value] of values.entries()) view.setFloat32(at + i * 4, value, true)
    const result = run(at)
    this.free(at)
    return result
  }

  withIntegers<T>(values: readonly number[], run: (at: number) => T): T {
    const at = this.calls.pdfium.wasmExports.malloc(values.length * 4)
    const view = this.#view()
    for (const [i, value] of values.entries()) view.setInt32(at + i * 4, value, true)
    const result = run(at)
    this.free(at)
    return result
  }

  withText<T>(text: string, run: (at: number) => T): T {
    const at = this.calls.pdfium.wasmExports.malloc(text.length * 2 + 2)
    const view = this.#view()
    for (let i = 0; i < text.length; i++) view.setUint16(at + i * 2, text.charCodeAt(i), true)
    view.setUint16(at + text.length * 2, 0, true)
    const result = run(at)
    this.free(at)
    return result
  }

  withTexts<T>(texts: readonly string[], run: (at: number) => T): T {
    const places: number[] = []
    const visit = (at: number): T => {
      const text = texts[at]
      if (text === undefined) return this.withIntegers(places, run)
      return this.withText(text, (place) => {
        places.push(place)
        return visit(at + 1)
      })
    }
    return visit(0)
  }

  floats(count: number, fill: (at: number) => boolean): readonly number[] | undefined {
    if (!fill(this.#scratch)) return undefined
    const view = this.#view()
    return Array.from({ length: count }, (_, i) => view.getFloat32(this.#scratch + i * 4, true))
  }

  integers(count: number, fill: (at: number) => boolean): readonly number[] | undefined {
    if (!fill(this.#scratch)) return undefined
    const view = this.#view()
    return Array.from({ length: count }, (_, i) => view.getInt32(this.#scratch + i * 4, true))
  }

  withBytes<T>(bytes: Uint8Array, run: (at: number) => T): T {
    const at = this.#hold(bytes)
    const result = run(at)
    this.free(at)
    return result
  }

  pair(fill: (first: number, second: number) => boolean): readonly number[] | undefined {
    if (!fill(this.#scratch, this.#scratch + 8)) return undefined
    const view = this.#view()
    return [view.getFloat64(this.#scratch, true), view.getFloat64(this.#scratch + 8, true)]
  }

  wide(read: (at: number, bytes: number) => number): string {
    return this.#text(read, 2)
  }

  narrow(read: (at: number, bytes: number) => number): string {
    return this.#text(read, 1)
  }

  sized(read: (at: number, length: number) => number): { readonly destination: number; readonly name: string } {
    const { malloc } = this.calls.pdfium.wasmExports
    const count = malloc(4)
    this.#view().setInt32(count, 0, true)
    read(0, count)
    const length = this.#view().getInt32(count, true)
    const at = malloc(Math.max(2, length))
    const destination = read(at, count)
    const view = this.#view()
    let name = ''
    for (let i = at; i < at + length - 2; i += 2) name += String.fromCharCode(view.getUint16(i, true))
    this.free(at)
    this.free(count)
    return { destination, name }
  }

  taken(at: number, length: number): Uint8Array {
    return memoryOf(this.calls.pdfium).slice(at, at + length)
  }

  pointer(give: (at: number) => number): { readonly at: number; readonly size: number } {
    const size = give(this.#scratch)
    return { at: this.#view().getUint32(this.#scratch, true), size }
  }

  free(at: number): void {
    this.calls.pdfium.wasmExports.free(at)
  }

  #saved(handle: number): Uint8Array {
    const { calls } = this
    const writer = calls.PDFiumExt_OpenFileWriter()
    calls.PDFiumExt_SaveAsCopy(handle, writer)
    const length = calls.PDFiumExt_GetFileWriterSize(writer)
    const at = calls.pdfium.wasmExports.malloc(length)
    calls.PDFiumExt_GetFileWriterData(writer, at, length)
    const bytes = this.taken(at, length)
    this.free(at)
    calls.PDFiumExt_CloseFileWriter(writer)
    return bytes
  }

  #hold(bytes: Uint8Array): number {
    const at = this.calls.pdfium.wasmExports.malloc(bytes.length)
    memoryOf(this.calls.pdfium).set(bytes, at)
    return at
  }

  #view(): DataView {
    return new DataView(memoryOf(this.calls.pdfium).buffer)
  }

  #text(read: (at: number, bytes: number) => number, unit: 1 | 2): string {
    const length = read(0, 0)
    if (length <= unit) return ''
    const at = this.calls.pdfium.wasmExports.malloc(length)
    read(at, length)
    const view = this.#view()
    let text = ''
    for (let i = at; i < at + length - unit; i += unit)
      text += String.fromCharCode(unit === 1 ? view.getUint8(i) : view.getUint16(i, true))
    this.free(at)
    return text
  }

  #close({ at, handle }: Opened): void {
    this.calls.FPDF_CloseDocument(handle)
    this.free(at)
  }
}

export async function loadPdfium(wasm: Uint8Array<ArrayBuffer>, fonts: Fonts = new Map()): Promise<Pdfium> {
  const { init } = await import('@embedpdf/pdfium')
  return new Pdfium(await init({ wasmBinary: wasm.slice().buffer }), fonts)
}
