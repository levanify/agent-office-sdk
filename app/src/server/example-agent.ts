import { randomUUID } from 'node:crypto'
import { Effect, Result, Schema } from 'effect'
import { giving, readAs } from '@office/core'
import { answerAbout, selectedItems } from './selection-chat.ts'
import { outside } from './outside.ts'
import { ChatFailure, editsFor, type Plan, type Responses } from './openai-chat.ts'
import { mostEdits, raised, SeenCell } from './raised-numbers.ts'

const Reply = giving({
  objects: Schema.optional(Schema.Array(Schema.Unknown)),
  operations: Schema.optional(Schema.Array(Schema.Struct({ id: Schema.String, permission: Schema.String }))),
  outline: Schema.optional(Schema.Array(Schema.Struct({ id: Schema.optional(Schema.String), title: Schema.String }))),
  status: Schema.optional(Schema.String),
  text: Schema.optional(
    Schema.Array(Schema.Struct({ place: Schema.String, text: Schema.String, kind: Schema.optional(Schema.String) })),
  ),
  id: Schema.optional(Schema.String),
  revision: Schema.optional(Schema.Finite),
  request: Schema.optional(Schema.String),
  seen: Schema.optional(Schema.String),
  type: Schema.optional(Schema.String),
  title: Schema.optional(Schema.String),
  range: Schema.optional(Schema.String),
  next: Schema.optional(Schema.String),
  cells: Schema.optional(Schema.Array(Schema.Array(SeenCell))),
  results: Schema.optional(
    Schema.Array(Schema.Struct({ id: Schema.String, type: Schema.String, title: Schema.String })),
  ),
})
type Reply = typeof Reply.Type
type ExactRevision = 'selection' | 'creation'
type Input = Readonly<Record<string, unknown>>
export const Asked = Schema.Struct({
  text: Schema.String.check(Schema.isMaxLength(10_000)),
  history: Schema.optional(
    Schema.Array(
      Schema.Struct({
        role: Schema.Literals(['user', 'assistant']),
        content: Schema.String.check(Schema.isMaxLength(4000)),
      }),
    ).check(Schema.isMaxLength(12)),
  ),
  mode: Schema.optional(Schema.Literals(['read', 'edit'])),
  selection: Schema.optional(
    Schema.Struct({
      file: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)),
      place: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000)),
      revision: Schema.Natural,
    }),
  ),
})
export type Asked = typeof Asked.Type
export type Say = (line: Readonly<Record<string, unknown>> & { readonly kind: 'text' | 'file' | 'request' }) => void
export interface AgentDoor {
  readonly office: string
  readonly key: string
  readonly generation: string
}

const changedSince = Schema.Struct({ error: Schema.Struct({ refused: Schema.Literal('changed_since') }) })
const changedDuringCreation = 'The new file changed before it could be filled. Review it before trying again.'
const staleSelection = 'The file changed. Select the current version and try again.'
const budget: readonly (readonly (string | number)[])[] = [
  ['Budget', '2026', '2027'],
  ['Revenue', 1200, 1350],
  ['Costs', -800, -870],
  ['Profit', '=B2+B3', '=C2+C3'],
]
export class ExampleAgent {
  readonly #door: AgentDoor
  readonly #say: Say
  readonly #pause: () => Effect.Effect<void>
  #request: string | undefined
  constructor(door: AgentDoor, say: Say, pause: () => Effect.Effect<void>) {
    this.#door = door
    this.#say = say
    this.#pause = pause
  }

  answer({ text, selection }: Asked) {
    return Effect.gen({ self: this }, function* () {
      const [, amount] = /(-?\d+(?:\.\d+)?)\s*%/.exec(text) ?? []
      if (amount !== undefined && selection !== undefined) yield* this.#raise(selection, Number(amount))
      else if (amount !== undefined) this.#say({ kind: 'text', text: 'Select some numbers in a spreadsheet first' })
      else if (/build|make/i.test(text)) yield* this.#build()
      else yield* this.#read()
    })
  }
  selected(respond: Responses, { selection, mode, text }: Asked, signal: AbortSignal) {
    return Effect.gen({ self: this }, function* () {
      if (selection === undefined || mode === undefined)
        return yield* new ChatFailure({ message: 'Choose a selection first' })
      const { file, place, revision } = selection
      const byId = place.startsWith('g_') && !place.includes('!')
      const drawing =
        byId ||
        (/^(?:'(?:[^']|'')+'|[^'!/]+)!/s.test(place) && !/!\$?[A-Z]+\$?[0-9]+(?::\$?[A-Z]+\$?[0-9]+)?$/i.test(place))
      const look = yield* this.#do('fetch', {
        id: file,
        what: drawing ? 'outline' : 'content',
        place,
        limit: 200,
      })
      if (
        drawing &&
        (look.type !== 'spreadsheet' || look.outline?.length !== 1 || (byId && look.outline[0]?.id !== place))
      )
        return yield* new ChatFailure({ message: 'Select one spreadsheet chart.' })
      if (look.revision !== revision || look.seen === undefined)
        return yield* new ChatFailure({ message: staleSelection })
      const items = yield* Effect.fromResult(selectedItems(look))
      signal.throwIfAborted()
      const { reply, edits } = yield* answerAbout(respond, text, mode, items, signal)
      signal.throwIfAborted()
      if (edits.length > 0) {
        yield* this.#change(file, [look], revision, edits, 'selection')
        this.#say({
          kind: 'file',
          id: file,
          type: look.type,
          title: look.title ?? 'Edited file',
          place,
          did: edits.length === 1 ? 'Changed one item' : `Changed ${edits.length} items`,
        })
      } else {
        const current = yield* this.#do('fetch', { id: file, what: 'capabilities', limit: 1 })
        signal.throwIfAborted()
        if (current.revision !== revision) return yield* new ChatFailure({ message: staleSelection })
        if (mode === 'edit') this.#say({ kind: 'text', text: 'No changes applied.' })
      }
      this.#say({ kind: 'text', text: reply })
    })
  }
  write({ files, reply }: Plan) {
    return Effect.gen({ self: this }, function* () {
      for (const file of files) {
        const { title, type } = file,
          { id, revision } = yield* this.#make(type, title)
        const place =
          type === 'spreadsheet'
            ? 'Sheet1!A1'
            : type === 'deck'
              ? file.slides[0] !== undefined && 'kind' in file.slides[0]
                ? 'Slide 1/Chart 1'
                : 'Slide 1/Title 1'
              : 'paragraph 1'
        yield* this.#edit(id, editsFor(file), revision)
        this.#say({ kind: 'file', id, type, title, place, did: 'Created in chat' })
      }
      this.#say({ kind: 'text', text: reply })
    })
  }
  #build() {
    return Effect.gen({ self: this }, function* () {
      const { id: folder } = yield* this.#make('folder', 'Budget 2027')
      const { id: sheet } = yield* this.#make('spreadsheet', 'Budget', folder)
      yield* this.#edit(sheet, [
        { edit: 'setCells', at: 'Sheet1!A1', values: budget },
        { edit: 'setStyle', range: 'A1:C1', font: { bold: true } },
      ])
      this.#say({
        kind: 'file',
        id: sheet,
        type: 'spreadsheet',
        title: 'Budget',
        place: 'Sheet1!A1:C4',
        did: 'Made the budget',
      })
      yield* this.#pause()
      const { id: page } = yield* this.#make('document', 'Budget note', folder)
      yield* this.#edit(page, [
        {
          edit: 'insertBlocks',
          where: 'end',
          blocks: [{ paragraph: 'Budget 2027', named: 'Heading 1' }, { paragraph: 'Profit grows from 400 to 480.' }],
        },
      ])
      this.#say({
        kind: 'file',
        id: page,
        type: 'document',
        title: 'Budget note',
        place: 'paragraph 2',
        did: 'Wrote a note',
      })
      yield* this.#pause()
      const { id: slides } = yield* this.#make('deck', 'Budget slides', folder)
      yield* this.#edit(slides, [
        {
          edit: 'addSlide',
          layout: 'Title and Content',
          where: 'end',
          title: 'Budget 2027',
          texts: ['Revenue 1,350\nProfit 480'],
        },
      ])
      this.#say({
        kind: 'file',
        id: slides,
        type: 'deck',
        title: 'Budget slides',
        place: 'Slide 1/Title 1',
        did: 'Made a slide',
      })
      this.#say({ kind: 'text', text: 'The budget, a note and a slide are ready.' })
    })
  }
  #raise({ file, place, revision }: NonNullable<Asked['selection']>, percent: number) {
    return Effect.gen({ self: this }, function* () {
      const looks = yield* this.#wholePlace(file, place, revision),
        [first] = looks,
        edits = looks.flatMap(({ range, cells }) => raised(range, cells ?? [], percent)),
        changed = edits.reduce((sum, { values }) => sum + values.length, 0)
      if (first?.cells === undefined) {
        this.#say({ kind: 'text', text: 'That is not a place with numbers' })
        return
      }
      if (changed === 0) {
        this.#say({ kind: 'text', text: 'Nobody typed a number in there. Formulas follow the numbers that they use' })
        return
      }
      if (edits.length > mostEdits) {
        this.#say({ kind: 'text', text: 'These numbers are in too many separate places. Select fewer' })
        return
      }
      yield* this.#pause()
      yield* this.#change(file, looks, revision, edits)
      this.#say({
        kind: 'file',
        id: file,
        type: 'spreadsheet',
        title: first.title ?? 'Spreadsheet',
        place,
        did: `${changed === 1 ? '1 number' : `${changed} numbers`} changed by ${percent}%`,
      })
      this.#say({
        kind: 'text',
        text: `${changed === 1 ? 'The number' : `The ${changed} numbers`} you selected went ${percent < 0 ? 'down' : 'up'} by ${Math.abs(percent)}%. Text and formulas stayed as they are.`,
      })
    })
  }
  #wholePlace(id: string, place: string, revision: number) {
    return Effect.gen({ self: this }, function* () {
      let looks: readonly Reply[] = []
      for (let after: string | undefined; ;) {
        const look = yield* this.#do('fetch', {
          id,
          what: 'content',
          place,
          revision,
          limit: 500,
          ...(after === undefined ? {} : { after }),
        })
        looks = [...looks, look]
        after = look.next
        if (after === undefined) return looks
      }
    })
  }
  #read() {
    return Effect.gen({ self: this }, function* () {
      const found = yield* this.#do('search', {}),
        sheet = found.results?.find((item) => item.type === 'spreadsheet')
      this.#say({
        kind: 'text',
        text:
          sheet === undefined
            ? 'There is no spreadsheet yet. Ask me to build the budget'
            : `The newest spreadsheet is ${sheet.title}`,
      })
    })
  }
  #make(type: string, title: string, into?: string) {
    return Effect.gen({ self: this }, function* () {
      const { id, revision } = yield* this.#do('create', {
        type,
        title,
        changeId: this.#changeId(),
        ...(into === undefined ? {} : { in: into }),
        ...(this.#request === undefined ? {} : { request: this.#request }),
      })
      if (id === undefined || revision === undefined)
        return yield* new ChatFailure({
          message: 'Office could not confirm creation. Check your files before retrying.',
        })
      return { id, revision }
    })
  }
  #edit(id: string, edits: readonly Input[], createdAt?: number) {
    return Effect.gen({ self: this }, function* () {
      const look = yield* this.#do('fetch', { id, what: 'content' })
      if (createdAt !== undefined && look.revision !== createdAt)
        return yield* new ChatFailure({ message: changedDuringCreation })
      yield* this.#change(id, [look], look.revision, edits, createdAt === undefined ? undefined : 'creation')
    })
  }
  #change(
    id: string,
    looks: readonly Reply[],
    baseRevision: number | undefined,
    edits: readonly Input[],
    exact?: ExactRevision,
  ) {
    return Effect.gen({ self: this }, function* () {
      const changed = yield* this.#do(
        'edit',
        {
          id,
          changeId: this.#changeId(),
          request: this.#request,
          seen: looks.map((look) => look.seen),
          reliedOn: looks.map((look) => look.seen),
          baseRevision,
          edits,
        },
        exact,
      )
      if (changed.status !== 'done')
        return yield* new ChatFailure({ message: 'Office requires approval before applying this change.' })
    })
  }
  #changeId(): string {
    return `${this.#door.generation}-${randomUUID()}`
  }
  #do(action: string, input: Input, exact?: ExactRevision) {
    return Effect.gen({ self: this }, function* () {
      const { office, key } = this.#door,
        answer = yield* outside(() =>
          fetch(`${office}/v1/${action}`, {
            method: 'POST',
            headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' },
            body: JSON.stringify({
              ...(this.#request === undefined ? {} : { request: this.#request }),
              ...input,
              ...(exact === undefined ? {} : { exactRevision: true }),
            }),
          }),
        )
      if (answer.status === 409 && exact !== undefined) {
        if (Result.isSuccess(readAs(changedSince, yield* outside(() => answer.json()))))
          return yield* new ChatFailure({ message: exact === 'creation' ? changedDuringCreation : staleSelection })
        return yield* new ChatFailure({
          message: 'Office could not apply the edit. Check the selection and try again.',
        })
      }
      if (!answer.ok)
        return yield* Effect.die(new Error(`${action} was refused: ${yield* outside(() => answer.text())}`))
      const reply = yield* Schema.decodeUnknownEffect(Reply)(yield* outside(() => answer.json())).pipe(
        Effect.catchTag('SchemaError', (error) => Effect.die(error)),
      )
      if (this.#request === undefined && reply.request !== undefined) {
        this.#request = reply.request
        this.#say({ kind: 'request', request: reply.request })
      }
      return reply
    })
  }
}
