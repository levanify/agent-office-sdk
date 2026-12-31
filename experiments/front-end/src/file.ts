// One open file. It lives outside React, and tells only those who follow a part that this part has changed.
import { mayReturn, question, start, step, type CellId, type Editor, type Event, type Waiting } from './states.ts'
type Go = () => void
/** What the connection does for this file. The server keeps a cell for us for two reasons: we are typing there (`hold`), or it has not yet decided about a text of ours for that cell (`send`). `letGo` ends only the first, so nobody else gets in while a text is on its way. */
export interface Server { readonly send: (text: Waiting) => void; readonly hold: (at: CellId) => void; readonly letGo: (at: CellId) => void }
export const cellId = (row: number, column: number): CellId => `${column}:${row}`

export class OpenFile {
  /** What the server has confirmed. What the person sees is this, with their own waiting texts on top. Nothing is ever written over it. */
  readonly #saved = new Map<CellId, string>(); #seen = 0; #waiting: ReadonlyMap<CellId, string> = new Map(); #editor: Editor = start(cellId(0, 0))
  readonly #followers = new Map<string, Set<Go>>(); readonly #watchers = new Set<(changed: ReadonlySet<CellId>) => void>(); readonly #server: Server
  readonly rows: number; readonly columns: number
  constructor(rows: number, columns: number, server: Server) { this.rows = rows; this.columns = columns; this.#server = server }
  readonly cell = (id: CellId) => this.#waiting.get(id) ?? this.#saved.get(id) ?? ''
  readonly editor = () => this.#editor
  readonly question = () => question(this.#editor)
  readonly mayReturn = () => mayReturn(this.#editor)
  readonly chosen = () => this.#editor.doing.at
  readonly following = () => [...this.#followers.values()].reduce((n, set) => n + set.size, 0) + this.#watchers.size
  readonly follow = (part: string, go: Go) => {
    const set = this.#followers.get(part) ?? new Set<Go>(); this.#followers.set(part, set.add(go))
    return () => { set.delete(go); if (set.size === 0 && this.#followers.get(part) === set) this.#followers.delete(part) }
  }
  /** For a picture, which follows every cell and decides itself whether it shows one of them. */
  readonly watch = (go: (changed: ReadonlySet<CellId>) => void) => { this.#watchers.add(go); return () => { this.#watchers.delete(go) } }

  /** From a person at this screen, or from the server about who may type where. */
  do(event: Event) { this.#change(event, this.#seen, new Map()) }
  /** From somebody else, or from the calculator, for one version of the file. What belongs to an older version than the newest we have seen changes nothing. */
  receive(version: number, saved: ReadonlyMap<CellId, string>) { this.#change(undefined, version, saved) }
  /** The server's answer to one text, with what it saved and in which version. Both in one step, so nobody sees the old number in between. */
  answered(kind: 'accepted' | 'refused', id: number, version: number, saved: ReadonlyMap<CellId, string>) { this.#change({ kind, id }, version, saved) }

  #change(event: Event | undefined, version: number, received: ReadonlyMap<CellId, string>) {
    const saved = version < this.#seen ? new Map<CellId, string>() : received; this.#seen = Math.max(this.#seen, version)
    const was = this.#editor, is = event ? step(was, event) : was, waiting = is.sending === was.sending ? this.#waiting : new Map(is.sending.map((w) => [w.at, w.text]))
    const before = new Map([...saved.keys(), ...is.sending === was.sending ? [] : [...this.#waiting.keys(), ...waiting.keys()]].map((id) => [id, this.cell(id)]))
    for (const [id, text] of saved) this.#saved.set(id, text)
    this.#waiting = waiting; this.#editor = is
    const changed = new Set([...before].filter(([id, text]) => this.cell(id) !== text).map(([id]) => id)), moved = was.doing.at !== is.doing.at
    const parts = [...changed, ...was.doing === is.doing ? [] : ['doing'], ...moved ? ['chosen', `at ${was.doing.at}`, `at ${is.doing.at}`] : [], ...question(was) === question(is) && mayReturn(was) === mayReturn(is) ? [] : ['question']]
    for (const part of parts) for (const go of Array.from(this.#followers.get(part) ?? [])) go()
    const drawn = was.doing === is.doing ? changed : new Set([...changed, was.doing.at, is.doing.at])
    if (drawn.size > 0) for (const go of Array.from(this.#watchers)) go(drawn)
    this.#say(was, is)
  }
  /** Nothing leaves while we are offline, and the server keeps no cell for someone who is gone. When we are back, everything that waits is sent again, under the same number. */
  #say(was: Editor, is: Editor) {
    const back = is.online && !was.online, mine = (s: Editor) => s.doing.kind === 'typing' ? s.doing.at : undefined
    if (!is.online) return
    const now = is.sending.filter((text) => back || text.id > was.made)
    for (const text of now) this.#server.send(text)
    if (!back && mine(was) !== undefined && mine(was) !== mine(is) && !now.some((text) => text.at === was.doing.at)) this.#server.letGo(was.doing.at)
    if (mine(is) !== undefined && (back || mine(was) !== mine(is))) this.#server.hold(is.doing.at)
  }
}
