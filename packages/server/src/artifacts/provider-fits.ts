import { isRefusal, type Change, type Context, type Refusal, type StoredEdit } from '@office/core'
import type { OpenFile } from './open-file.ts'
import type { ServedType } from './served-type.ts'

export function newestOf(newest: (stored: StoredEdit) => StoredEdit | Refusal, change: Change): Change {
  const each = (stored: StoredEdit): StoredEdit => {
      const now = newest(stored)
      if (isRefusal(now)) throw new Error(now.message)
      return now
    },
    { edits, undo } = change.recorded,
    now = { edits: edits.map(each), undo: undo.map(each) }
  return now.edits.every((e, i) => e === edits[i]) && now.undo.every((e, i) => e === undo[i])
    ? change
    : { ...change, recorded: { ...change.recorded, ...now } }
}
export function withoutNumbersIn(
  copy: OpenFile,
  edits: (context: Context) => readonly StoredEdit[],
  now: string,
): void {
  let n = 0
  const done = copy.accept(
    edits({
      ids: { next: () => `lost${++n}` },
      author: '',
      now,
      linked: () => undefined,
      upload: () => undefined,
    }),
    { now, fresh: 'no' },
    {},
    'projection',
  )
  if ('refusal' in done) throw new Error(`Lost numbers could not be hidden: ${done.refusal.message}`)
}
export function mustFit<Reader, Writer extends Reader>(
  type: ServedType<Reader, Writer>,
): { readonly office: boolean; readonly links: boolean } {
  const { name, exportSelection } = type
  if (name !== type.core.name) throw new TypeError(`The ${name} provider uses the ${type.core.name} engine`)
  const office = [type.endings, type.readOffice, type.writeOffice].some((member) => member !== undefined)
  const links = [type.links, type.linksShown].some((member) => member !== undefined)
  if (
    office &&
    (!Array.isArray(type.endings) || typeof type.readOffice !== 'function' || typeof type.writeOffice !== 'function')
  )
    throw new TypeError(`The ${name} Office provider needs endings, readOffice and writeOffice`)
  for (const [format, writer] of [
    ['xls', 'writeXls'],
    ['xlsb', 'writeXlsb'],
  ] as const) {
    const enabled = type.endings?.includes(format) === true
    if (
      (enabled || type[writer] !== undefined) &&
      (!enabled || name !== 'spreadsheet' || typeof type[writer] !== 'function')
    )
      throw new TypeError(
        `An ${format.toUpperCase()} provider needs the spreadsheet engine, the ${format} ending and ${writer}`,
      )
  }
  if (
    type.delimited !== undefined &&
    (name !== 'spreadsheet' ||
      !office ||
      typeof type.delimited.read !== 'function' ||
      typeof type.delimited.write !== 'function')
  )
    throw new TypeError('Configured text settings require a workbook reader and writer')
  const ods = type.endings?.includes('ods') === true
  if ((ods || type.writeOds !== undefined) && (!ods || name !== 'spreadsheet' || typeof type.writeOds !== 'function'))
    throw new TypeError('An ODS provider needs the spreadsheet engine, the ods ending and writeOds')
  if (type.convert !== undefined && (name !== 'document' || typeof type.convert !== 'function'))
    throw new TypeError('Only a document provider can make other text files')
  if (links && (typeof type.links !== 'function' || typeof type.linksShown !== 'function'))
    throw new TypeError(`The ${name} link provider needs links and linksShown`)
  if (exportSelection !== undefined && (office || typeof exportSelection !== 'function'))
    throw new TypeError('A selection exporter needs a write-only provider')
  return { office, links }
}
