import { refuse } from '@office/core'
import { z } from 'zod'
import type { SelectedRange } from './range.ts'

interface Entry {
  readonly isNullObject: boolean
  readonly load: (names: string) => void
  readonly getRangeOrNullObject: () => SelectedRange & { readonly isNullObject: boolean }
}

export interface WorkbookNames {
  readonly getItemOrNullObject: (name: string) => Entry
}

const identifier = z.string().max(255).regex(/^[\p{L}_][\p{L}\p{N}_.]*$/u)
const entry = z.object({
  name: identifier, type: z.literal('Range'), visible: z.literal(true), scope: z.literal('Workbook'), formula: z.string().max(1024),
})

function localAddress(text: string, sheet: string) {
  const quoted = "'" + sheet.replaceAll("'", "''") + "'!"
  if (text.startsWith(quoted)) return text.slice(quoted.length)
  const simple = sheet + '!'
  return text.startsWith(simple) ? text.slice(simple.length) : undefined
}

export async function namedRange(names: WorkbookNames | undefined, selected: SelectedRange, name: string, sync: () => Promise<unknown>) {
  if (!identifier.safeParse(name).success) return refuse('invalid', 'Enter a valid workbook name.')
  const unavailable = refuse('unsupported', 'Choose a visible workbook name referring directly to one range on this sheet.')
  if (typeof names?.getItemOrNullObject !== 'function') return unavailable
  const item = names.getItemOrNullObject(name), active = selected.worksheet
  const load = async () => {
    item.load('name,scope,type,visible,formula')
    active.load('id,name')
    await sync()
  }
  await load()
  if (item.isNullObject) return refuse('deleted', 'Check the workbook name and try again.')
  const first = entry.safeParse(item), sheet = active.name, id = active.id
  if (!first.success || first.data.name !== name || typeof sheet !== 'string' || typeof id !== 'string') return unavailable
  const formula = first.data.formula, absolute = localAddress(formula.replace(/^=/, ''), sheet)
  if (absolute === undefined || !/^\$[A-Z]{1,3}\$[1-9]\d{0,6}(?::\$[A-Z]{1,3}\$[1-9]\d{0,6})?$/.test(absolute)) return unavailable
  if (typeof item.getRangeOrNullObject !== 'function') return unavailable
  const range = item.getRangeOrNullObject()
  const verify = async () => {
    await load()
    const now = entry.safeParse(item)
    if (item.isNullObject || range.isNullObject || !now.success || now.data.name !== name || now.data.formula !== formula ||
      active.id !== id || active.name !== sheet || range.worksheet.id !== id || range.worksheet.name !== sheet ||
      typeof range.address !== 'string' || localAddress(range.address, sheet)?.replaceAll('$', '') !== absolute.replaceAll('$', '')) {
      return refuse('changed_since', 'Review the named range again.')
    }
    return undefined
  }
  return { range, identity: { definedName: name }, verify }
}
