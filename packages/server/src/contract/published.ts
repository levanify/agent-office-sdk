import {
  jsonSchema,
  taking,
  actions,
  sessionFor,
  artifactKinds,
  fileKinds,
  previewMeaning,
  previewsIn,
  reasons,
  type ActionName,
} from '@office/core'
import { Schema } from 'effect'
import { problemsIn } from './strict-form.ts'

const refusals = (): readonly string[] => [
  ...reasons,
  'not_found',
  'no_session',
  'closed',
  'request_closed',
  'other_request',
  'went_back',
  'moved',
  'too_many',
  'too_large',
  'password_needed',
  'wrong_password',
  'took_too_long',
  'again',
  'server',
  'unreachable',
]
export interface PublishedEdit {
  readonly name: string
  readonly does: string
  readonly role: string
  readonly refuses: readonly string[]
  readonly input: Schema.Codec<unknown, unknown>
  readonly example: unknown
}
const inputOf = (schema: Schema.Codec<unknown, unknown>): unknown => jsonSchema(schema, 'input')

type Installed = Pick<ReadonlyMap<string, unknown>, 'has'> & { readonly get?: (kind: string) => unknown }
export function publishedAction(
  name: ActionName,
  installed: Installed,
): { readonly input: unknown; readonly does: string } {
  const action = actions[name],
    kinds = artifactKinds.filter((kind) => installed.has(kind))
  const choices = [...kinds, 'folder']
  if (name === 'session') {
    const { does, input } = sessionFor(installed)
    return { does, input: inputOf(input) }
  }
  if (name === 'create')
    return {
      does: 'Make a ' + choices.join(' or '),
      input: inputOf(taking({ ...actions.create.input.fields, type: Schema.Literals(choices) })),
    }
  if (name === 'search')
    return {
      does: action.does,
      input: inputOf(taking({ ...actions.search.input.fields, type: Schema.optional(Schema.Literals(choices)) })),
    }
  if (name === 'fetch') {
    const hint = kinds.length === 0 ? '' : ' For capabilities before creation use ' + kinds.join(' or ')
    const id = actions.fetch.input.fields.id.annotate({
      description: 'An ID we gave you, or the address of a file, review or approval.' + hint,
    })
    return { does: action.does, input: inputOf(taking({ ...actions.fetch.input.fields, id })) }
  }
  return { does: action.does, input: inputOf(action.input) }
}

const Properties = Schema.Record(Schema.String, Schema.Unknown)
function publishedReply(name: ActionName, installed: Installed): unknown {
  if (name === 'session') return jsonSchema(sessionFor(installed).reply)
  const known = [...artifactKinds.filter((kind) => installed.has(kind)), 'folder', 'workspace']
  const { type, objects } = actions.fetch.reply.schema.fields,
    inObjects = objects.schema.members[0].value.ast
  return jsonSchema(actions[name].reply, 'output', (ast, printed) => {
    if (ast === type.ast)
      return { ...printed, 'x-known': known, description: 'One of ' + known.join(', ') + ', or a word we add later' }
    if (ast !== inObjects || installed.has('pdf')) return printed
    const { pdf: _, ...properties } = Schema.decodeUnknownSync(Properties)(printed['properties'])
    return { ...printed, properties }
  })
}

export class Contract {
  readonly #replies: ReadonlyMap<ActionName, unknown>
  constructor() {
    this.#replies = new Map([...ActionNames.literals].map((name) => [name, jsonSchema(actions[name].reply)]))
  }
  check(name: ActionName, reply: unknown): readonly string[] {
    return problemsIn(this.#replies.get(name) ?? {}, reply, name)
  }
  replyOf(name: ActionName): unknown {
    return this.#replies.get(name)
  }
  inputOf(name: ActionName, installed: Installed = new Set<string>(fileKinds)): unknown {
    return publishedAction(name, installed).input
  }
  describe(
    { version, speaks }: { readonly version: string; readonly speaks: readonly string[] },
    edits: ReadonlyMap<string, readonly PublishedEdit[]>,
  ): unknown {
    const previews = previewsIn(edits)
    return {
      version,
      speaks,
      ...(previews.length === 0 ? {} : { preview: { means: previewMeaning, kinds: previews } }),
      refusals: refusals(),
      actions: Object.fromEntries(
        ActionNames.literals.map((name) => {
          const a = actions[name],
            { does, input } = publishedAction(name, edits)
          return [
            name,
            {
              kind: a.kind,
              role: a.role,
              does,
              ...('roles' in a ? { roles: a.roles } : {}),
              ...('order' in a ? { order: a.order } : {}),
              input,
              reply: publishedReply(name, edits),
              errors: refusals(),
            },
          ]
        }),
      ),
      edits: Object.fromEntries(
        [...edits].map(([type, list]) => [
          type,
          list.map((e) => ({
            name: e.name,
            does: e.does,
            role: e.role,
            refuses: e.refuses,
            input: inputOf(e.input),
            example: e.example,
          })),
        ]),
      ),
    }
  }
}
const ActionNames = Schema.Literals([
  'search',
  'fetch',
  'download',
  'open',
  'upload',
  'create',
  'edit',
  'undo',
  'restore',
  'merge',
  'share',
  'delete',
  'decide',
  'session',
])
