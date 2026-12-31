import { versionedFunction } from '../../calculator/named-in.ts'
import { registeredFormula, signatureOf } from '../../changing/registered-formula.ts'
import { taking, defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import { storeFormula } from '../../calculator/formula-text.ts'
import { SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { findName, tableNames, whyBadName } from '../../changing/name-rules.ts'
import { comingOf, putNames, spillingNow } from '../../changing/names-that-grow.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { Touches } from '../../changing/touching.ts'
import { formulaFrom } from '../../changing/where.ts'
import { refusingFormulas } from '../../changing/new-formulas.ts'
import { loadFormula } from '../../calculator/formula-text.ts'
import { readSpot } from '../../model/address.ts'
import { StoredFormula } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfDefined } from '../../model/place.ts'
import type { DefinedName, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

interface Named {
  readonly name: UserText
  readonly sheet?: SheetId | undefined
  readonly means: StoredFormula
  readonly note?: UserText | undefined
}
function withName(book: WorkbookReader, { name, sheet, means, note }: Named): readonly DefinedName[] {
  const old = findName(book, name, sheet),
    next = {
      name: old?.name ?? name,
      means,
      hidden: false,
      ...(sheet === undefined ? {} : { sheet }),
      ...(note === undefined ? (old?.note === undefined ? {} : { note: old.note }) : { note }),
    }
  return old === undefined ? [...book.names, next] : book.names.map((n) => (n === old ? next : n))
}

export const setName = defineEdit<WorkbookReader, Workbook>()({
  name: 'setName',
  version: 1,
  role: 'editor',
  says: 'Give cells, a number or a formula a name, or register a typed workbook function',
  input: taking({
    onConflict: Schema.optional(Schema.Literals(['refuse', 'replace'])),
    signature: Schema.optional(signatureOf),
    name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(300)),
    means: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(8_000)).annotate({
      description:
        'Cells such as Revenue!B3:B6, or a formula such as =0.05. With =, parts without $ move with the cell, as seen from A1',
    }),
    sheet: Schema.optional(
      SheetName.annotate({ description: 'Only for this sheet. Left out, the name works everywhere' }),
    ),
    note: Schema.optional(Schema.String.check(Schema.isMaxLength(255))),
  }),
  stored: record({
    createOnly: Schema.optional(Schema.Literal(true)),
    name: UserText,
    sheet: Schema.optional(SheetId),
    means: StoredFormula,
    note: Schema.optional(UserText),
  }),
  refuses: ['deleted', 'bad_name', 'name_taken', 'unsupported'],
  resolve: (book, { name, means: source, sheet, note, signature, onConflict }, { later }) => {
    if (signature !== undefined) {
      if (sheet !== undefined) return refuse('invalid', 'Register a function for the entire workbook')
      if (book.names.some((n) => n.name.toLowerCase() === name.toLowerCase()))
        return refuse('name_taken', 'That function version exists. Use another version')
    } else if (versionedFunction(name))
      return refuse('bad_name', 'Supply the signature to register a versioned workbook function')
    const means = signature === undefined ? source : registeredFormula(name, source, signature)
    if (isRefusal(means)) return means
    const id = sheet === undefined ? undefined : sheetSaid(book, sheet),
      address = !means.startsWith('='),
      home = isRefusal(id) ? undefined : (id ?? book.sheets[0]?.id)
    if (isRefusal(id)) return id
    if (home === undefined) return refuse('invalid', 'This workbook has no sheet')
    if (
      address &&
      sheet === undefined &&
      readSpot(means)?.sheet === undefined &&
      readSpot(means) !== undefined &&
      book.sheets.length > 1
    )
      return refuse('invalid', `Name the sheet as well, such as Revenue!${means}`)
    const formula = formulaFrom(book, address ? `=${means}` : means, { sheet: home }),
      wrong = isRefusal(formula)
        ? formula
        : refusingFormulas(book, later, signature === undefined ? name : undefined)(formula, home)
    if (isRefusal(formula)) return formula
    if (wrong !== undefined) return wrong
    const parts = formula.parts.map((p) =>
      typeof p === 'string'
        ? p
        : {
            ...p,
            sheet: p.sheet ?? home,
            ...(address ? { fixed: { fromRow: true, toRow: true, fromColumn: true, toColumn: true } } : {}),
          },
    )
    return {
      ...(onConflict === 'refuse' ? { createOnly: true as const } : {}),
      name: words(name),
      means: storeFormula({ ...formula, parts }),
      ...(id === undefined ? {} : { sheet: id }),
      ...(note === undefined ? {} : { note: words(note) }),
    }
  },
  check: (book, { name, sheet, createOnly }) => {
    if (createOnly === true && findName(book, name, sheet) !== undefined)
      return refuse('name_taken', 'Choose a different name or explicitly replace this definition')
    if (sheet !== undefined && book.sheet(sheet) === undefined) return missing('That sheet')
    const bad = whyBadName(name)
    return bad !== undefined
      ? saysNo(bad)
      : tableNames(book).some((t) => t.toLowerCase() === name.toLowerCase())
        ? refuse('name_taken', `There is a table called ${name} already. Choose another name`)
        : undefined
  },
  touches: (book, { name, sheet, means, note }) => {
    const touches = new Touches(book),
      home = sheet ?? book.sheets[0]?.id
    touches.writes(placeOfDefined(name), 'content')
    if (home !== undefined) touches.formulas(home, [loadFormula(means)])
    for (const [id, coming] of comingOf(spillingNow(book, name, withName(book, { name, sheet, means, note }))))
      touches.contents(id, coming)
    return touches.done({ writes: placeFrom('names'), what: 'content' })
  },
  apply: (book, { name, sheet, means, note }) =>
    undoable(book, (to) => {
      putNames(to, name, withName(book, { name, sheet, means, note }))
    }),
  example: { name: 'Growth', means: 'Revenue!D3:D7' },
})
