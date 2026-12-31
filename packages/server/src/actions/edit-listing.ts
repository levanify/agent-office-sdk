import { taking, jsonSchema, refuse, type Refusal, type Role } from '@office/core'
import { Schema } from 'effect'
import type { EditListing, Served } from '../artifacts/open-file.ts'
import { needs } from '../access/roles.ts'
import type { Answer } from './handler.ts'
import { folderEdits } from './folder-edits.ts'
import { takesInWords } from './takes-in-words.ts'

interface Listed {
  readonly name: string
  readonly does: string
  readonly takes: Schema.Codec<unknown, unknown>
  readonly example: unknown
}
export const renaming = {
  name: 'rename',
  does: 'Gives the file another title',
  takes: taking({ title: Schema.String.check(Schema.isMaxLength(255), Schema.isPattern(/\S/)) }),
  example: { edit: 'rename', title: 'Budget 2027' },
} as const
const inFull = (edits: readonly Listed[]): Answer['body'] => {
  const { takes, shared } = takesInWords(edits)
  return {
    edits: edits.map(({ name, does, example }) => ({ name, does, takes: takes.get(name), example })),
    ...(Object.keys(shared).length === 0 ? {} : { shared }),
  }
}
const listing = (all: readonly Listed[], names: string | undefined): Answer['body'] | Refusal => {
  if (names === undefined) return { edits: all.map(({ name, does }) => ({ name, does })) }
  const wanted = names.split(/[\s,]+/).filter((n) => n !== ''),
    found = all.filter((e) => wanted.includes(e.name))
  const missing = wanted.filter((w) => !found.some((f) => f.name === w)),
    notThere = `There is no edit called ${missing.join(', ')}. There are: ${all.map((e) => e.name).join(', ')}`
  return missing.length === 0
    ? inFull(found)
    : found.length === 0
      ? refuse('invalid', notThere)
      : { ...inFull(found), notThere }
}
const fromType = (e: EditListing): Listed => ({
  name: e.name,
  does: `${e.says}${e.role === 'commenter' ? '. Commenters may do this' : ''}`,
  takes: e.input,
  example: e.example,
})
export const editListing = (type: Served, names: string | undefined): Answer['body'] | Refusal =>
  listing([...type.edits.filter((e) => e.isSaid && e.name !== renaming.name).map(fromType), renaming], names)
export const commonEdits = (type: Served): readonly Listed[] =>
  type.edits.filter((e) => e.isSaid && type.common.includes(e.name)).map(fromType)
export const folderListing = (names: string | undefined): Answer['body'] | Refusal =>
  listing(
    Object.entries(folderEdits).map(([name, e]) => ({ name, ...e })),
    names,
  )

export function operationsOf(
  type: Served,
  role: Role | undefined,
  onlyReads: boolean,
  draft: boolean,
  name: string | undefined,
  after: string | undefined,
  limit: number,
): Answer['body'] | Refusal {
  const registered = type.edits.map((e) =>
    e.name === renaming.name ? { ...e, input: renaming.takes, example: renaming.example, says: renaming.does } : e,
  )
  const prefix = type.name + '.formula.',
    byFormula = name === 'formulas' || name?.startsWith(prefix) === true
  const visible = registered.filter((edit) => edit.isSaid)
  const write = visible.find((edit) => edit.name === 'setCells'),
    formulas = type.formulas ?? []
  const all =
    byFormula && write !== undefined
      ? formulas
          .filter((item) => name === 'formulas' || name === prefix + item.name)
          .map((item) => ({
            ...write,
            id: prefix + item.name,
            says: 'Use ' + item.syntax + ' in a formula string beginning with = in setCells values.',
          }))
      : visible
          .filter((e) => name === undefined || name === e.name || name === type.name + '.' + e.name)
          .toSorted((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))
          .map((edit) => ({
            ...edit,
            id: type.name + '.' + edit.name,
            says:
              edit === write && formulas.length > 0
                ? edit.says + '. Fetch capabilities with place "formulas" for installed functions.'
                : edit.says,
          }))
  if (name !== undefined && (all.length === 0 || (name !== 'formulas' && all.length !== 1)))
    return refuse('invalid', 'Choose one operation ID from the list of capabilities for this file')
  const start = Number(after ?? 0),
    page = all.slice(start, start + limit)
  const operations = page.map((e) => ({
    id: e.id,
    name: e.name,
    version: e.version,
    action: 'edit',
    does: e.says,
    role: e.role,
    refuses: e.refuses,
    permission:
      onlyReads || (draft && e.name === renaming.name)
        ? 'denied'
        : role === undefined
          ? 'requires_file'
          : needs(role, e.role) === undefined
            ? 'allowed'
            : 'denied',
    ...(name === undefined || name === 'formulas'
      ? {}
      : { schema: jsonSchema(e.input, 'input'), ...(byFormula ? {} : { example: e.example }) }),
  }))
  return {
    operations,
    capabilities: { ...type.capabilities, endings: type.endings },
    ...(start + page.length < all.length ? { next: String(start + page.length) } : {}),
  }
}
