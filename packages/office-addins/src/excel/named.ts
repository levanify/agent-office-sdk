import { type Asked } from '../model/host-call.ts'
import { readAs, refuse } from '@office/core'
import { Effect, Result, Schema } from 'effect'
import type { SelectedRange } from './range.ts'

interface Entry {
  readonly isNullObject: boolean
  readonly load: (names: string) => void
  readonly getRangeOrNullObject: () => SelectedRange & { readonly isNullObject: boolean }
}

export interface WorkbookNames {
  readonly getItemOrNullObject: (name: string) => Entry
}

const identifier = Schema.String.check(Schema.isMaxLength(255), Schema.isPattern(/^[\p{L}_][\p{L}\p{N}_.]*$/u))
const entry = Schema.Struct({
  name: identifier,
  type: Schema.Literal('Range'),
  visible: Schema.Literal(true),
  scope: Schema.Literal('Workbook'),
  formula: Schema.String.check(Schema.isMaxLength(1024)),
})

function localAddress(text: string, sheet: string) {
  const quoted = "'" + sheet.replaceAll("'", "''") + "'!"
  if (text.startsWith(quoted)) return text.slice(quoted.length)
  const simple = sheet + '!'
  return text.startsWith(simple) ? text.slice(simple.length) : undefined
}

export function namedRange(
  names: WorkbookNames | undefined,
  selected: SelectedRange,
  name: string,
  sync: () => Asked<unknown>,
) {
  return Effect.gen(function* () {
    if (Result.isFailure(readAs(identifier, name))) return refuse('invalid', 'Enter a valid workbook name.')
    const unavailable = refuse(
      'unsupported',
      'Choose a visible workbook name referring directly to one range on this sheet.',
    )
    if (typeof names?.getItemOrNullObject !== 'function') return unavailable
    const item = names.getItemOrNullObject(name),
      active = selected.worksheet
    const load = () =>
      Effect.gen(function* () {
        item.load('name,scope,type,visible,formula')
        active.load('id,name')
        yield* sync()
      })
    yield* load()
    if (item.isNullObject) return refuse('deleted', 'Check the workbook name and try again.')
    const first = readAs(entry, item),
      sheet = active.name,
      id = active.id
    if (Result.isFailure(first) || first.success.name !== name || typeof sheet !== 'string' || typeof id !== 'string')
      return unavailable
    const formula = first.success.formula,
      absolute = localAddress(formula.replace(/^=/, ''), sheet)
    if (absolute === undefined || !/^\$[A-Z]{1,3}\$[1-9]\d{0,6}(?::\$[A-Z]{1,3}\$[1-9]\d{0,6})?$/.test(absolute))
      return unavailable
    if (typeof item.getRangeOrNullObject !== 'function') return unavailable
    const range = item.getRangeOrNullObject()
    const verify = () =>
      Effect.gen(function* () {
        yield* load()
        const now = readAs(entry, item)
        if (
          item.isNullObject ||
          range.isNullObject ||
          Result.isFailure(now) ||
          now.success.name !== name ||
          now.success.formula !== formula ||
          active.id !== id ||
          active.name !== sheet ||
          range.worksheet.id !== id ||
          range.worksheet.name !== sheet ||
          typeof range.address !== 'string' ||
          localAddress(range.address, sheet)?.replaceAll('$', '') !== absolute.replaceAll('$', '')
        ) {
          return refuse('changed_since', 'Review the named range again.')
        }
        return undefined
      })
    return { range, identity: { definedName: name }, verify }
  })
}
