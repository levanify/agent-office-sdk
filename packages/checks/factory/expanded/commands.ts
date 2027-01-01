import { createHash } from 'node:crypto'
import { pdf } from '@office/pdf'
import { jsonSchema, actions } from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import type { Schema } from 'effect'

const shape = (value: Schema.Codec<unknown, unknown>): string =>
  createHash('sha256')
    .update(JSON.stringify(jsonSchema(value, 'input')))
    .digest('hex')
interface Command {
  readonly id: string
  readonly operation: string
  readonly purpose: string
  readonly inputs: string
  readonly outputs: string
  readonly family: string
}
const commandKey = (name: string): string => name.replaceAll(/([a-z])([A-Z])/g, '$1-$2').toUpperCase()
export function commands() {
  const service = Object.entries(actions).map(([operation, action]) => ({
    id: 'ACTION-' + operation.toUpperCase(),
    operation,
    family: 'Lifecycle',
    purpose: action.does,
    inputs: action.role + ' request under schema ' + shape(action.input),
    outputs: action.kind + ' reply under schema ' + shape(action.reply),
    route: operation === 'session' ? 'session' : action.kind === 'reads' ? 'fetch' : 'governed',
    acceptance:
      'Call ' +
      operation +
      ' through the three public clients. Validate the returned artifact, audit trail, denied role and stale revision against the declared result.',
    parents: ['WORK-K1'],
    lines: [2118, 2189],
  }))
  const registered = [sheet, doc, deck, pdf].flatMap((type) =>
    type.edits.map((edit) => ({
      id: 'CMD-' + type.name.toUpperCase() + '-' + commandKey(edit.name),
      operation: type.name + '.edit.' + edit.name,
      family: 'Command',
      purpose: edit.says,
      inputs:
        edit.role +
        ' v' +
        String(edit.version) +
        ' ' +
        JSON.stringify(edit.example) +
        ' under schema ' +
        shape(edit.input),
      outputs:
        'Change only resolved ' +
        type.name +
        ' targets. Compare the stored revision and undo. Check refusals ' +
        (edit.refuses.length === 0 ? 'at the action boundary' : edit.refuses.join(', ')),
      route: 'edit',
      acceptance:
        'Exercise ' +
        edit.name +
        ' on an independent ' +
        type.name +
        ' fixture. Check the reopened effect, original after undo, retry without duplication and refusal without mutation.',
      parents: ['ACTION-EDIT'],
      lines: [2135, 2189],
    })),
  )
  return [...service, ...registered]
}
export function drift(current: readonly Command[], contracts: readonly Command[]): readonly string[] {
  const expected = new Map(contracts.map((one) => [one.id, one])),
    found = new Set<string>(),
    errors: string[] = []
  for (const one of current) {
    const prior = expected.get(one.id)
    if (found.has(one.id)) errors.push(one.id + ' duplicate registration')
    if (prior === undefined) errors.push(one.id + ' missing specification')
    else if (
      prior.inputs !== one.inputs ||
      prior.outputs !== one.outputs ||
      prior.operation !== one.operation ||
      prior.purpose !== one.purpose
    )
      errors.push(one.id + ' changed contract')
    found.add(one.id)
  }
  for (const one of contracts) if (!found.has(one.id)) errors.push(one.id + ' removed registration')
  return errors
}

const generated = new Map([
  ['deck', 'packages/checks/src/decks/every-edit.test.ts'],
  ['spreadsheet', 'packages/sheet/src/changing/every-edit.test.ts'],
  ['document', 'packages/checks/src/documents/every-edit.test.ts'],
])
export function editCase(spec: Pick<Command, 'operation' | 'id'>, file: string, title: string): string | undefined {
  const [host = '', verb, edit] = spec.operation.split('.')
  if (verb !== 'edit' || edit === undefined || generated.get(host) !== file || !spec.id.startsWith('CMD-'))
    return undefined
  const prefix = /^(?:[A-Z]\d{2} )+/.exec(title)?.[0]
  if (prefix === undefined || !title.startsWith(prefix + edit + ' ')) return undefined
  if (host === 'document') return title.replace(prefix + edit + ' ', prefix + '%s ')
  return title.replace(prefix + edit + ' ', '${proves} ${edit} ').replace(/\([1-9]\d*\)$/, '(${i + 1})')
}

export function formulaDrift(
  names: readonly string[],
  specs: readonly string[],
  claims: readonly string[],
): readonly string[] {
  const installed = new Set<string>(),
    registered = new Set(specs),
    mapped = new Set(claims),
    errors: string[] = []
  for (const name of names) {
    const id = 'FN-' + name.replaceAll('.', '_')
    if (installed.has(id)) errors.push(id + ' ambiguous formula name')
    if (!registered.has(id)) errors.push(id + ' missing specification')
    if (!mapped.has(id)) errors.push(id + ' missing behavioral claim')
    installed.add(id)
  }
  for (const id of mapped) if (!installed.has(id)) errors.push(id + ' claimed but not installed')
  return errors
}
