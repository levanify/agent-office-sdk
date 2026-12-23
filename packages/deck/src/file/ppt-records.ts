import { NotAnOfficeFile } from '@office/ooxml'

export const damaged = (why: string): NotAnOfficeFile =>
  new NotAnOfficeFile(`This PowerPoint 97–2003 file is damaged, so we cannot read it. ${why}`)

const mostPieces = 500_000
export class Room {
  #left = mostPieces
  readonly take = (pieces: number): void => {
    this.#left -= pieces
    if (this.#left < 0) throw new NotAnOfficeFile('This PowerPoint file has too many shapes and words to open')
  }
}
export interface OldRecord {
  readonly type: number
  readonly version: number
  readonly instance: number
  readonly data: DataView
}
export const kinds = {
  document: 1000,
  documentAtom: 1001,
  slide: 1006,
  slideAtom: 1007,
  notes: 1008,
  environment: 1010,
  slidePersist: 1011,
  macros: 1023,
  macrosAtom: 1024,
  mainMaster: 1016,
  slideShow: 1017,
  links: 1033,
  drawingGroup: 1035,
  drawing: 1036,
  documentInfo: 2000,
  fonts: 2005,
  colours: 2032,
  placeholder: 3011,
  recolour: 4078,
  outlineText: 3998,
  textHeader: 3999,
  textWide: 4000,
  textStyle: 4001,
  masterStyle: 4003,
  animation: 4116,
  tags: 5000,
  tag: 5002,
  tagData: 5003,
  comment: 12000,
  timeline: 0xf144,
  textNarrow: 4008,
  font: 4023,
  words: 4026,
  linkNumber: 4051,
  link: 4055,
  slideNumberField: 4056,
  textLink: 4063,
  slideList: 4080,
  action: 4082,
  actionAtom: 4083,
  dateField: 4087,
  genericDateField: 4088,
  headerField: 4089,
  footerField: 4090,
  headersFooters: 4057,
  headersFootersAtom: 4058,
  userEdit: 4085,
  persistDirectory: 6002,
  drawingStore: 0xf000,
  pictureStore: 0xf001,
  slideDrawing: 0xf002,
  shapeGroup: 0xf003,
  shape: 0xf004,
  pictureEntry: 0xf007,
  groupFrame: 0xf009,
  shapeAtom: 0xf00a,
  properties: 0xf00b,
  textBox: 0xf00d,
  childAnchor: 0xf00f,
  anchor: 0xf010,
  clientData: 0xf011,
  moreProperties: 0xf122,
} as const
const head = 8,
  mostRecords = 200_000

export function recordAt(data: DataView, at: number): OldRecord {
  if (at < 0 || at + head > data.byteLength) throw damaged('A record lies outside the file')
  const first = data.getUint16(at, true),
    length = data.getUint32(at + 4, true)
  if (length > data.byteLength - at - head) throw damaged('A record is longer than the file')
  return {
    type: data.getUint16(at + 2, true),
    version: first & 0xf,
    instance: first >> 4,
    data: new DataView(data.buffer, data.byteOffset + at + head, length),
  }
}
export function recordsIn({ data }: Pick<OldRecord, 'data'>): readonly OldRecord[] {
  const all: OldRecord[] = []
  for (let at = 0; at + head <= data.byteLength;) {
    const record = recordAt(data, at)
    all.push(record)
    if (all.length > mostRecords) throw damaged('It has too many records')
    at += head + record.data.byteLength
  }
  return all
}
export const ofKind = (all: readonly OldRecord[], type: number, instance?: number): OldRecord | undefined =>
  all.find((r) => r.type === type && (instance === undefined || r.instance === instance))
export const bytesOf = ({ data }: OldRecord): Uint8Array =>
  new Uint8Array(data.buffer, data.byteOffset, data.byteLength)
export function wideText(data: DataView, from = 0, to = data.byteLength): string {
  let text = ''
  for (let at = from; at + 2 <= to; at += 2) text += String.fromCharCode(data.getUint16(at, true))
  return text
}
export function narrowText(data: DataView): string {
  let text = ''
  for (let at = 0; at < data.byteLength; at++) text += String.fromCharCode(data.getUint8(at))
  return text
}
export class Cursor {
  readonly #data: DataView
  #at = 0
  constructor(data: DataView) {
    this.#data = data
  }
  #take(size: number): number {
    const at = this.#at
    if (at + size > this.#data.byteLength) throw damaged('A record ends too early')
    this.#at += size
    return at
  }
  get left(): number {
    return this.#data.byteLength - this.#at
  }
  readonly byte = (): number => this.#data.getUint8(this.#take(1))
  readonly short = (): number => this.#data.getUint16(this.#take(2), true)
  readonly signed = (): number => this.#data.getInt16(this.#take(2), true)
  readonly long = (): number => this.#data.getUint32(this.#take(4), true)
  readonly whole = (): number => this.#data.getInt32(this.#take(4), true)
  readonly skip = (size: number): void => {
    this.#take(size)
  }
}
