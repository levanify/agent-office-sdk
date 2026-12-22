import { randomUUID } from 'node:crypto'
import { z } from 'zod'
import { answerAbout, selectedItems } from './selection-chat.ts'
import { ChatFailure, editsFor, type Plan, type Responses } from './openai-chat.ts'
import { mostEdits, raised, SeenCell } from './raised-numbers.ts'

const Reply = z.looseObject({
  objects: z.array(z.unknown()).optional(),
  operations: z.array(z.object({ id: z.string(), permission: z.string() })).optional(),
  outline: z.array(z.object({ id: z.string().optional(), title: z.string() })).optional(),
  status: z.string().optional(),
  text: z.array(z.object({ place: z.string(), text: z.string(), kind: z.string().optional() })).optional(),
  id: z.string().optional(),
  revision: z.number().optional(),
  request: z.string().optional(),
  seen: z.string().optional(),
  type: z.string().optional(),
  title: z.string().optional(),
  range: z.string().optional(),
  next: z.string().optional(),
  cells: z.array(z.array(SeenCell)).optional(),
  results: z.array(z.object({ id: z.string(), type: z.string(), title: z.string() })).optional(),
})
type Reply = z.infer<typeof Reply>
type ExactRevision = 'selection' | 'creation'
type Input = Readonly<Record<string, unknown>>
export const Asked = z.object({
  text: z.string().max(10_000),
  history: z
    .array(z.object({ role: z.enum(['user', 'assistant']), content: z.string().max(4000) }))
    .max(12)
    .optional(),
  mode: z.enum(['read', 'edit']).optional(),
  selection: z
    .object({ file: z.string().min(1).max(200), place: z.string().min(1).max(2000), revision: z.int().nonnegative() })
    .optional(),
})
export type Asked = z.infer<typeof Asked>
export type Say = (line: Readonly<Record<string, unknown>> & { readonly kind: 'text' | 'file' | 'request' }) => void
export interface AgentDoor {
  readonly office: string
  readonly key: string
  readonly generation: string
}

const changedSince = z.object({ error: z.object({ refused: z.literal('changed_since') }) })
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
  readonly #pause: () => Promise<void>
  #request: string | undefined
  constructor(door: AgentDoor, say: Say, pause: () => Promise<void>) {
    this.#door = door
    this.#say = say
    this.#pause = pause
  }

  async answer({ text, selection }: Asked): Promise<void> {
    const [, amount] = /(-?\d+(?:\.\d+)?)\s*%/.exec(text) ?? []
    if (amount !== undefined && selection !== undefined) await this.#raise(selection, Number(amount))
    else if (amount !== undefined) this.#say({ kind: 'text', text: 'Select some numbers in a spreadsheet first' })
    else if (/build|make/i.test(text)) await this.#build()
    else await this.#read()
  }
  async selected(respond: Responses, { selection, mode, text }: Asked, signal: AbortSignal): Promise<void> {
    if (selection === undefined || mode === undefined) throw new ChatFailure('Choose a selection first')
    const { file, place, revision } = selection
    const byId = place.startsWith('g_') && !place.includes('!')
    const drawing =
      byId ||
      (/^(?:'(?:[^']|'')+'|[^'!/]+)!/s.test(place) && !/!\$?[A-Z]+\$?[0-9]+(?::\$?[A-Z]+\$?[0-9]+)?$/i.test(place))
    const look = await this.#do('fetch', {
      id: file,
      what: drawing ? 'outline' : place.startsWith('b_') && !place.includes('!') ? 'object' : 'content',
      place,
      limit: 200,
    })
    if (
      drawing &&
      (look.type !== 'spreadsheet' || look.outline?.length !== 1 || (byId && look.outline[0]?.id !== place))
    )
      throw new ChatFailure('Select one spreadsheet chart.')
    if (look.revision !== revision || look.seen === undefined) throw new ChatFailure(staleSelection)
    const selected = selectedItems(look, place)
    const items = look.type === 'board' ? await this.#boardSelection(file, revision, selected, signal) : selected
    signal.throwIfAborted()
    const { reply, edits } = await answerAbout(respond, text, mode, items, signal)
    signal.throwIfAborted()
    if (edits.length > 0) {
      await this.#change(file, [look], revision, edits, 'selection')
      this.#say({
        kind: 'file',
        id: file,
        type: look.type,
        title: look.title ?? 'Edited file',
        place,
        did: edits.length === 1 ? 'Changed one item' : `Changed ${edits.length} items`,
      })
    } else {
      const current = await this.#do('fetch', { id: file, what: 'capabilities', limit: 1 })
      signal.throwIfAborted()
      if (current.revision !== revision) throw new ChatFailure(staleSelection)
      if (mode === 'edit') this.#say({ kind: 'text', text: 'No changes applied.' })
    }
    this.#say({ kind: 'text', text: reply })
  }
  async #boardSelection(id: string, revision: number, items: ReturnType<typeof selectedItems>, signal: AbortSignal) {
    const first = items[0]
    if (first === undefined) throw new ChatFailure('Select a Board frame.')
    const visited = new Set([first.at])
    let parent = first.parent,
      unlocked = first.writable
    while (parent !== undefined) {
      signal.throwIfAborted()
      if (visited.has(parent) || visited.size >= 32) throw new ChatFailure('Choose a frame in a shallower group.')
      visited.add(parent)
      const look = await this.#do('fetch', { id, what: 'object', place: parent, limit: 1 })
      if (look.type !== 'board' || look.revision !== revision) throw new ChatFailure(staleSelection)
      const ancestor = selectedItems(look, parent)[0]
      if (ancestor === undefined) throw new ChatFailure(staleSelection)
      unlocked = unlocked && ancestor.writable
      parent = ancestor.parent
    }
    signal.throwIfAborted()
    const permission = await this.#do('fetch', { id, what: 'capabilities', place: 'board.renameFrame' })
    if (permission.revision !== revision) throw new ChatFailure(staleSelection)
    const allowed =
      permission.operations?.some((op) => op.id === 'board.renameFrame' && op.permission === 'allowed') === true
    return [{ ...first, writable: unlocked && allowed }]
  }
  async write({ files, reply }: Plan): Promise<void> {
    for (const file of files) {
      const { title, type } = file,
        { id, revision } = await this.#make(type, title)
      const place =
        type === 'spreadsheet'
          ? 'Sheet1!A1'
          : type === 'deck'
            ? file.slides[0] !== undefined && 'kind' in file.slides[0]
              ? 'Slide 1/Chart 1'
              : 'Slide 1/Title 1'
            : 'paragraph 1'
      await this.#edit(id, editsFor(file), revision)
      this.#say({ kind: 'file', id, type, title, place, did: 'Created in chat' })
    }
    this.#say({ kind: 'text', text: reply })
  }
  async #build(): Promise<void> {
    const { id: folder } = await this.#make('folder', 'Budget 2027')
    const { id: sheet } = await this.#make('spreadsheet', 'Budget', folder)
    await this.#edit(sheet, [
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
    await this.#pause()
    const { id: page } = await this.#make('document', 'Budget note', folder)
    await this.#edit(page, [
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
    await this.#pause()
    const { id: slides } = await this.#make('deck', 'Budget slides', folder)
    await this.#edit(slides, [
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
  }
  async #raise({ file, place, revision }: NonNullable<Asked['selection']>, percent: number): Promise<void> {
    const looks = await this.#wholePlace(file, place, revision),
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
    await this.#pause()
    await this.#change(file, looks, revision, edits)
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
  }
  async #wholePlace(id: string, place: string, revision: number): Promise<readonly Reply[]> {
    let looks: readonly Reply[] = []
    for (let after: string | undefined; ;) {
      const look = await this.#do('fetch', {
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
  }
  async #read(): Promise<void> {
    const found = await this.#do('search', {}),
      sheet = found.results?.find((item) => item.type === 'spreadsheet')
    this.#say({
      kind: 'text',
      text:
        sheet === undefined
          ? 'There is no spreadsheet yet. Ask me to build the budget'
          : `The newest spreadsheet is ${sheet.title}`,
    })
  }
  async #make(type: string, title: string, into?: string): Promise<{ readonly id: string; readonly revision: number }> {
    const { id, revision } = await this.#do('create', {
      type,
      title,
      changeId: this.#changeId(),
      ...(into === undefined ? {} : { in: into }),
      ...(this.#request === undefined ? {} : { request: this.#request }),
    })
    if (id === undefined || revision === undefined)
      throw new ChatFailure('Office could not confirm creation. Check your files before retrying.')
    return { id, revision }
  }
  async #edit(id: string, edits: readonly Input[], createdAt?: number): Promise<void> {
    const look = await this.#do('fetch', { id, what: 'content' })
    if (createdAt !== undefined && look.revision !== createdAt) throw new ChatFailure(changedDuringCreation)
    await this.#change(id, [look], look.revision, edits, createdAt === undefined ? undefined : 'creation')
  }
  async #change(
    id: string,
    looks: readonly Reply[],
    baseRevision: number | undefined,
    edits: readonly Input[],
    exact?: ExactRevision,
  ): Promise<void> {
    const changed = await this.#do(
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
    if (changed.status !== 'done') throw new ChatFailure('Office requires approval before applying this change.')
  }
  #changeId(): string {
    return `${this.#door.generation}-${randomUUID()}`
  }
  async #do(action: string, input: Input, exact?: ExactRevision): Promise<Reply> {
    const { office, key } = this.#door,
      answer = await fetch(`${office}/v1/${action}`, {
        method: 'POST',
        headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' },
        body: JSON.stringify({
          ...(this.#request === undefined ? {} : { request: this.#request }),
          ...input,
          ...(exact === undefined ? {} : { exactRevision: true }),
        }),
      })
    if (answer.status === 409 && exact !== undefined) {
      if (changedSince.safeParse(await answer.json()).success)
        throw new ChatFailure(exact === 'creation' ? changedDuringCreation : staleSelection)
      throw new ChatFailure('Office could not apply the edit. Check the selection and try again.')
    }
    if (!answer.ok) throw new Error(`${action} was refused: ${await answer.text()}`)
    const reply = Reply.parse(await answer.json())
    if (this.#request === undefined && reply.request !== undefined) {
      this.#request = reply.request
      this.#say({ kind: 'request', request: reply.request })
    }
    return reply
  }
}
