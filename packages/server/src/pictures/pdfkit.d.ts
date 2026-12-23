declare module 'pdfkit' {
  interface PdfGradient {
    stop(at: number, colour: string, opacity?: number): PdfGradient
  }
  interface PdfImage {
    readonly width: number
    readonly height: number
    readonly obj: { end(): void } | null
    embed(document: PDFDocument): void
  }
  interface PdfEntry {
    addItem(title: string, options?: { readonly top: number; readonly left: number }): PdfEntry
  }
  interface PdfReference {
    readonly id: number
  }
  interface EmbeddedFont {
    readonly id: string
    readonly subset: { includeGlyph(glyph: number): number }
    readonly unicode: (readonly number[] | undefined)[]
    readonly widths: (number | undefined)[]
    ref(): PdfReference
  }
  interface PdfOptions {
    readonly autoFirstPage?: boolean
    readonly font?: null
    readonly compress?: boolean
    readonly bufferPages?: boolean
    readonly info?: Readonly<Record<string, string | Date>>
    readonly lang?: string
    readonly displayTitle?: boolean
    readonly pdfVersion?: string
  }
  type PdfColour = string | PdfGradient
  export default class PDFDocument {
    constructor(options?: PdfOptions)
    readonly page: { readonly fonts: Record<string, PdfReference> }
    readonly outline: PdfEntry
    readonly _font: EmbeddedFont
    on(event: 'data', hear: (part: Uint8Array) => void): this
    on(event: 'end', hear: () => void): this
    on(event: 'error', hear: (problem: Error) => void): this
    end(): void
    addPage(options: { readonly size: readonly [number, number]; readonly margin: number }): this
    addContent(text: string): this
    font(bytes: Uint8Array): this
    save(): this
    restore(): this
    transform(a: number, b: number, c: number, d: number, e: number, f: number): this
    path(path: string): this
    clip(rule?: 'even-odd' | 'non-zero'): this
    fill(colour: PdfColour, rule?: 'even-odd' | 'non-zero'): this
    fillColor(colour: PdfColour, opacity?: number): this
    fillOpacity(opacity: number): this
    strokeOpacity(opacity: number): this
    stroke(colour: PdfColour): this
    lineWidth(width: number): this
    lineCap(cap: 'butt' | 'round' | 'square'): this
    lineJoin(join: 'miter' | 'round' | 'bevel'): this
    dash(lengths: number[], options?: { readonly phase?: number }): this
    undash(): this
    linearGradient(fromX: number, fromY: number, toX: number, toY: number): PdfGradient
    radialGradient(
      fromX: number,
      fromY: number,
      fromRadius: number,
      toX: number,
      toY: number,
      toRadius: number,
    ): PdfGradient
    openImage(bytes: Uint8Array): PdfImage
    image(picture: PdfImage, x: number, y: number, options: { readonly width: number; readonly height: number }): this
    link(x: number, y: number, width: number, height: number, to: string): this
    goTo(x: number, y: number, width: number, height: number, name: string): this
    addNamedDestination(name: string, kind: 'XYZ', x: number, y: number, zoom: null): void
  }
}
