import {
  actions,
  sessionFor,
  artifactKinds,
  fileKinds,
  previewMeaning,
  previewsIn,
  reasons,
  type ActionName,
} from '@office/core'
import { z } from 'zod'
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
  readonly input: z.ZodType
  readonly example: unknown
}
const inputOf = (schema: z.ZodType): unknown => z.toJSONSchema(schema, { io: 'input', unrepresentable: 'any' })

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
      input: inputOf(actions.create.input.extend({ type: z.enum(choices) })),
    }
  if (name === 'search')
    return { does: action.does, input: inputOf(actions.search.input.extend({ type: z.enum(choices).optional() })) }
  if (name === 'fetch') {
    const hint = kinds.length === 0 ? '' : ' For capabilities before creation use ' + kinds.join(' or ')
    const id = actions.fetch.input.shape.id.describe(
      'An ID we gave you, or the address of a file, review or approval.' + hint,
    )
    return { does: action.does, input: inputOf(actions.fetch.input.extend({ id })) }
  }
  return { does: action.does, input: inputOf(action.input) }
}

function publishedReply(name: ActionName, installed: Installed): unknown {
  if (name === 'session') return z.toJSONSchema(sessionFor(installed).reply)
  const known = [...artifactKinds.filter((kind) => installed.has(kind)), 'folder', 'workspace']
  const { type, objects } = actions.fetch.reply.shape
  return z.toJSONSchema(actions[name].reply, {
    override: ({ zodSchema, jsonSchema }) => {
      if (zodSchema === type) {
        jsonSchema['x-known'] = known
        jsonSchema.description = 'One of ' + known.join(', ') + ', or a word we add later'
      }
      if (zodSchema === objects.unwrap().element && jsonSchema.properties !== undefined) {
        if (!installed.has('pdf')) delete jsonSchema.properties['pdf']
      }
    },
  })
}

export class Contract {
  readonly #replies: ReadonlyMap<ActionName, unknown>
  constructor() {
    this.#replies = new Map([...ActionNames.options].map((name) => [name, z.toJSONSchema(actions[name].reply)]))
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
        ActionNames.options.map((name) => {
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
const ActionNames = z.enum([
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
