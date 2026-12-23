import {
  boardPageEdits,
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
const advertised = z.array(z.object({ name: z.string(), isSaid: z.boolean().optional() }))
export function importsPages(installed: Installed) {
  const parsed = z.union([advertised, z.object({ edits: advertised })]).safeParse(installed.get?.('board'))
  if (!parsed.success) return false
  const edits = Array.isArray(parsed.data) ? parsed.data : parsed.data.edits
  return boardPageEdits.every((name) => edits.some((edit) => edit.name === name && edit.isSaid !== false))
}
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
  if (name === 'download') {
    const { input, does } = actions.download
    return installed.has('records')
      ? { does: does + ' or a .records contact base', input: inputOf(input) }
      : { does, input: inputOf(input.extend({ format: input.shape.format.exclude(['records']) })) }
  }
  if (name === 'create')
    return {
      does: 'Make a ' + choices.join(' or '),
      input: inputOf(
        (importsPages(installed)
          ? actions.create.input
          : installed.has('board')
            ? actions.create.input.omit({ boardPages: true })
            : actions.create.input.omit({ boardTemplate: true, boardPages: true })
        ).extend({
          type: z.enum(choices),
        }),
      ),
    }
  if (name === 'search')
    return { does: action.does, input: inputOf(actions.search.input.extend({ type: z.enum(choices).optional() })) }
  const paired = installed.has('board') && installed.has('records')
  if (name === 'edit' && !paired)
    return {
      does: action.does,
      input: inputOf(
        installed.has('board')
          ? actions.edit.input.omit({ boardAt: true })
          : actions.edit.input.omit({ boardAt: true, boardReveal: true, boardRoom: true }),
      ),
    }
  if (name === 'fetch') {
    const hint = kinds.length === 0 ? '' : ' For capabilities before creation use ' + kinds.join(' or ')
    const id = actions.fetch.input.shape.id.describe(
      'An ID we gave you, or the address of a file, review or approval.' + hint,
    )
    const input = actions.fetch.input.extend({ id })
    return {
      does: action.does,
      input: inputOf(
        installed.has('records')
          ? paired
            ? input
            : input.omit({ boardAt: true })
          : input.omit({ boardAt: true, recordOrder: true, recordGrid: true, recordFilter: true, recordGroup: true }),
      ),
    }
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
        if (!installed.has('board')) delete jsonSchema.properties['frame']
        if (!installed.has('records')) {
          delete jsonSchema.properties['fields']
          delete jsonSchema.properties['record']
        }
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
