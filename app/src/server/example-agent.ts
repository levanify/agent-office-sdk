import { randomUUID } from 'node:crypto'
import { z } from 'zod'

const Cell = z.object({ value: z.union([z.string(), z.number(), z.boolean(), z.null()]).optional(), formula: z.string().optional() })
const Reply = z.looseObject({ id: z.string().optional(), revision: z.number().optional(), request: z.string().optional(), seen: z.string().optional(), type: z.string().optional(), title: z.string().optional(), range: z.string().optional(), cells: z.array(z.array(Cell)).optional(), results: z.array(z.object({ id: z.string(), type: z.string(), title: z.string() })).optional() })
type Reply = z.infer<typeof Reply>
type Input = Readonly<Record<string, unknown>>
export const Asked = z.object({ text: z.string().max(10_000), selection: z.object({ file: z.string(), place: z.string(), revision: z.number() }).optional() })
export type Asked = z.infer<typeof Asked>
export type Say = (line: Readonly<Record<string, unknown>> & { readonly kind: 'text' | 'file' | 'request' }) => void
export interface AgentDoor { readonly office: string; readonly key: string; readonly generation: string }

const budget: readonly (readonly (string | number)[])[] = [['Budget', '2026', '2027'], ['Revenue', 1200, 1350], ['Costs', -800, -870], ['Profit', '=B2+B3', '=C2+C3']]
export class ExampleAgent {
  readonly #door: AgentDoor
  readonly #say: Say
  readonly #pause: () => Promise<void>
  #request: string | undefined
  constructor(door: AgentDoor, say: Say, pause: () => Promise<void>) { this.#door = door; this.#say = say; this.#pause = pause }

  async answer({ text, selection }: Asked): Promise<void> {
    const [, amount] = /(-?\d+(?:\.\d+)?)\s*%/.exec(text) ?? []
    if (amount !== undefined && selection !== undefined) await this.#raise(selection, Number(amount))
    else if (amount !== undefined) this.#say({ kind: 'text', text: 'Select some numbers in a spreadsheet first' })
    else if (/build|make/i.test(text)) await this.#build()
    else await this.#read()
  }
  async #build(): Promise<void> {
    const folder = await this.#make('folder', 'Budget 2027')
    const sheet = await this.#make('spreadsheet', 'Budget', folder)
    await this.#edit(sheet, [{ edit: 'setCells', at: 'Sheet1!A1', values: budget }, { edit: 'setStyle', range: 'A1:C1', font: { bold: true } }])
    this.#say({ kind: 'file', id: sheet, type: 'spreadsheet', title: 'Budget', place: 'Sheet1!A1:C4', did: 'Made the budget' })
    await this.#pause()
    const page = await this.#make('document', 'Budget note', folder)
    await this.#edit(page, [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Budget 2027', named: 'Heading 1' }, { paragraph: 'Profit grows from 400 to 480.' }] }])
    this.#say({ kind: 'file', id: page, type: 'document', title: 'Budget note', place: 'paragraph 2', did: 'Wrote a note' })
    await this.#pause()
    const slides = await this.#make('deck', 'Budget slides', folder)
    await this.#edit(slides, [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: 'Budget 2027', texts: ['Revenue 1,350\nProfit 480'] }])
    this.#say({ kind: 'file', id: slides, type: 'deck', title: 'Budget slides', place: 'Slide 1/Title 1', did: 'Made a slide' })
    this.#say({ kind: 'text', text: 'The budget, a note and a slide are ready.' })
  }
  async #raise({ file, place, revision }: NonNullable<Asked['selection']>, percent: number): Promise<void> {
    const look = await this.#do('fetch', { id: file, what: 'content', place, revision })
    if (look.cells === undefined) { this.#say({ kind: 'text', text: 'That is not a place with numbers' }); return }
    const values = look.cells.map((row) => row.map(({ value, formula }) => formula === undefined && typeof value === 'number' ? Math.round(value * (100 + percent)) / 100 : formula ?? value ?? null))
    await this.#pause()
    await this.#change(file, look, revision, [{ edit: 'setCells', at: place.replace(/:[^:]*$/, ''), values }])
    this.#say({ kind: 'file', id: file, type: 'spreadsheet', title: look.title ?? 'Spreadsheet', place, did: `Changed by ${percent}%` })
    this.#say({ kind: 'text', text: `The numbers you selected went up by ${percent}%.` })
  }
  async #read(): Promise<void> {
    const found = await this.#do('search', {}), sheet = found.results?.find((item) => item.type === 'spreadsheet')
    this.#say({ kind: 'text', text: sheet === undefined ? 'There is no spreadsheet yet. Ask me to build the budget' : `The newest spreadsheet is ${sheet.title}` })
  }
  async #make(type: string, title: string, into?: string): Promise<string> {
    const { id } = await this.#do('create', { type, title, changeId: this.#changeId(), ...(into === undefined ? {} : { in: into }), ...(this.#request === undefined ? {} : { request: this.#request }) })
    if (id === undefined) throw new Error(`The server made no ${type}`)
    return id
  }
  async #edit(id: string, edits: readonly Input[]): Promise<void> { const look = await this.#do('fetch', { id, what: 'content' }); await this.#change(id, look, look.revision, edits) }
  async #change(id: string, look: Reply, baseRevision: number | undefined, edits: readonly Input[]): Promise<void> {
    await this.#do('edit', { id, changeId: this.#changeId(), request: this.#request, seen: [look.seen], reliedOn: [look.seen], baseRevision, edits })
  }
  #changeId(): string { return `${this.#door.generation}-${randomUUID()}` }
  async #do(action: string, input: Input): Promise<Reply> {
    const { office, key } = this.#door, answer = await fetch(`${office}/v1/${action}`, { method: 'POST', headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' }, body: JSON.stringify({ ...(this.#request === undefined ? {} : { request: this.#request }), ...input }) })
    if (!answer.ok) throw new Error(`${action} was refused: ${await answer.text()}`)
    const reply = Reply.parse(await answer.json())
    if (this.#request === undefined && reply.request !== undefined) { this.#request = reply.request; this.#say({ kind: 'request', request: reply.request }) }
    return reply
  }
}
