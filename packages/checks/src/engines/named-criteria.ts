import { attribute, child, childrenOf, mapElements, OfficePackage, textOf, withChildren } from '@office/ooxml'
import { streamsIn } from './old-workbook.ts'

interface Change {
  readonly sheet: string
  readonly cell: string
  readonly converted: string
  readonly original: string
}

function* records(stream: Buffer, offset: number) {
  for (let at = offset; at + 4 <= stream.length;) {
    const kind = stream.readUInt16LE(at),
      length = stream.readUInt16LE(at + 2)
    if (kind === 0xa) return
    if (kind === 0x2f) throw Error('Encrypted workbook')
    if (at + 4 + length > stream.length) throw RangeError('Truncated BIFF record')
    yield { kind, body: stream.subarray(at + 4, at + 4 + length) }
    at += 4 + length
  }
  throw RangeError('Incomplete BIFF stream')
}

function label(bytes: Buffer, offset: number, count: number) {
  const wide = bytes[offset] === 1
  const end = offset + 1 + count * (wide ? 2 : 1)
  if (end > bytes.length) throw RangeError('Truncated BIFF name')
  return bytes.toString(wide ? 'utf16le' : 'latin1', offset + 1, end)
}

function directory(stream: Buffer, existing: ReadonlySet<string>) {
  const names: string[] = [],
    sheets: { readonly name: string; readonly start: number }[] = []
  const seen = new Set<string>(),
    occupied = new Set(existing)
  for (const { kind, body } of records(stream, 0)) {
    if (kind === 0x85 && body[5] === 0)
      sheets.push({ name: label(body, 7, body.readUInt8(6)), start: body.readUInt32LE() })
    if (kind !== 0x18) continue
    const name = label(body, 14, body.readUInt8(3)),
      key = name.toLowerCase()
    if (seen.has(key)) occupied.add(key)
    seen.add(key)
    const plain = body.readUInt16LE() === 0 && body.readUInt16LE(4) === 0 && body.readUInt16LE(8) === 0
    names.push(plain && /^[a-z_][a-z_0-9]*$/i.test(name) && !/^(true|false|[a-z]{1,3}[0-9]+)$/i.test(name) ? name : '')
  }
  return { names, sheets, occupied }
}

function decode(tokens: Buffer, names: readonly string[], occupied: ReadonlySet<string>) {
  if (tokens.length < 8 || tokens[0] !== 0x43) return undefined
  const name = names[tokens.readUInt32LE(1) - 1]
  if (name === undefined || name === '' || occupied.has(name.toLowerCase())) return undefined
  let at = 5,
    arithmetic = ''
  if (tokens[at] === 0x1e && tokens[at + 3] === 0x06) {
    arithmetic = '/' + tokens.readUInt16LE(at + 1)
    at += 4
  }
  const operator = ['<', '<=', '=', '>=', '>', '<>'][(tokens.at(-1) ?? 0) - 9]
  if (operator === undefined) return undefined
  const prefix = arithmetic + operator
  if (tokens[at] === 0x1d && tokens.length === at + 3 && (tokens[at + 1] === 0 || tokens[at + 1] === 1)) {
    const literal = prefix + (tokens[at + 1] === 1 ? 'TRUE' : 'FALSE')
    return { converted: '#NAME?' + literal + '()', original: name + literal }
  }
  if (tokens[at] !== 0x1e || tokens.length !== at + 4) return undefined
  const literal = prefix + tokens.readUInt16LE(at + 1)
  return { converted: '#NAME?' + literal, original: name + literal }
}

function cellName(body: Buffer) {
  let column = body.readUInt16LE(2) + 1,
    text = ''
  while (column > 0) {
    text = String.fromCharCode(65 + ((column - 1) % 26)) + text
    column = Math.floor((column - 1) / 26)
  }
  return text + (body.readUInt16LE() + 1)
}

export function withSourceCriteria(source: Uint8Array, converted: Uint8Array) {
  const workbook = streamsIn(source)?.get('Workbook')
  if (workbook === undefined) throw Error('Missing original workbook')
  const stream = Buffer.from(workbook)
  if (stream.readUInt16LE() !== 0x809 || stream.readUInt16LE(4) !== 0x600) throw Error('Expected BIFF8')
  const pack = OfficePackage.open(converted),
    main = 'xl/workbook.xml',
    book = pack.xml(main)
  const existing = new Set(
    childrenOf(child(book, 'definedNames'), 'definedName').map(
      (entry) => attribute(entry, 'name')?.toLowerCase() ?? '',
    ),
  )
  const { names, sheets, occupied } = directory(stream, existing)
  const entries = childrenOf(child(book, 'sheets'), 'sheet')
  if (entries.length !== sheets.length) throw RangeError('Different sheet count')
  const changes: Change[] = []
  for (const [i, { name: sheet, start }] of sheets.entries()) {
    const entry = entries[i],
      rel = pack
        .relations(main)
        .find((r) => r.id === attribute(entry, 'r:id') && !r.external && r.type.endsWith('/worksheet'))
    if (sheet !== attribute(entry, 'name') || rel === undefined) throw RangeError('Different sheet identity')
    const tree = pack.xml(rel.target)
    if (tree === undefined) throw RangeError('Missing sheet')
    const candidates = new Map<string, Change>()
    for (const { kind, body } of records(stream, start)) {
      if (kind !== 6 || body.length < 22 || body.readUInt16LE(20) !== body.length - 22) continue
      const expression = decode(body.subarray(22), names, occupied)
      if (expression !== undefined) {
        const cell = cellName(body)
        if (candidates.has(cell)) throw RangeError('Repeated original formula')
        candidates.set(cell, { sheet, cell, ...expression })
      }
    }
    if (candidates.size === 0) continue
    const revised = mapElements(tree, (cell) => {
      if (cell.name !== 'c') return cell
      const candidate = candidates.get(attribute(cell, 'r') ?? ''),
        formula = child(cell, 'f')
      if (
        candidate === undefined ||
        formula === undefined ||
        textOf(formula) !== candidate.converted ||
        attribute(formula, 't') !== undefined
      )
        return cell
      changes.push(candidate)
      return withChildren(
        cell,
        cell.children.map((part) => (part === formula ? withChildren(formula, [candidate.original]) : part)),
      )
    })
    if (revised !== tree) pack.setXml(rel.target, revised)
  }
  return { changes, bytes: changes.length === 0 ? converted : pack.save() }
}
