import type { NotTaken } from '@office/core'
import { Followers, plainMessage } from '@office/draw/editor'
import { keysOfSpot, placeOfKeys } from './choice-keys.ts'
import { recalculate, setCells, type Written } from './raw-edits.ts'
import type { ReportCell } from './report-here.ts'
import type { SheetView } from './sheet-view.ts'

const says = 'Run report'
export interface ReportSent {
  readonly changes: readonly (ReportCell & { readonly value: Written })[]
  readonly revision: number
  readonly allowed?: string | undefined
}
type Run =
  | { readonly kind: 'ready' }
  | { readonly kind: 'saving' }
  | { readonly kind: 'refused'; readonly message: string; readonly allows: string | undefined }
const ready = { kind: 'ready' } as const
export class ReportRun {
  readonly followers = new Followers()
  readonly #view: SheetView
  readonly #leave: () => void
  #state: Run = ready
  #isLeft = false
  #hasMore = false
  #turn = 0
  constructor(view: SheetView, leave: () => void) {
    this.#view = view
    this.#leave = leave
  }
  get state(): Run {
    return this.#state
  }
  #set(state: Run): void {
    this.#state = state
    this.followers.tell('run')
  }
  readonly leave = (): void => {
    this.#isLeft = true
    this.#leave()
  }
  readonly inputsChanged = (): void => {
    if (this.#state.kind === 'refused') this.#set(ready)
    else if (this.#state.kind === 'saving') this.#hasMore = true
  }
  readonly send = ({ changes, revision, allowed }: ReportSent): void => {
    const view = this.#view,
      { host } = view,
      [first] = changes,
      place = first === undefined ? undefined : this.#placeOf(first)
    if (this.#state.kind === 'saving' || place === undefined || host.view().revision !== revision) return
    this.#hasMore = false
    const turn = ++this.#turn
    const over = (refused?: NotTaken): void => {
        if (turn !== this.#turn) return
        this.#turn++
        stop()
        draft.cancel()
        if (refused !== undefined) this.#refused(refused, allowed)
        else if (this.#hasMore) this.#set(ready)
        else this.leave()
      },
      draft = host.begin({ place, was: '', finish: () => undefined, refused: over }),
      look = (): void => {
        if (this.#state.kind !== 'saving' || host.view().waiting > 0) return
        view.lifetime.after(0, () => {
          if (this.#state.kind === 'saving' && host.view().waiting === 0) over()
        })
      },
      stop = view.lifetime.follow(host.subscribe, look)
    const writes = changes.map(({ at, value }) => setCells(at, [[value]], true)),
      edits = allowed === undefined ? writes : writes.map((edit) => ({ ...edit, [allowed]: true })),
      message = view.request([...edits, recalculate()], says, { draft })
    if (message !== undefined) {
      over({ reason: 'refused', message, by: undefined })
      return
    }
    if (turn !== this.#turn) return
    this.#set({ kind: 'saving' })
    look()
  }
  #placeOf({ sheet, spot }: ReportCell): string | undefined {
    const home = this.#view.sheetOf(sheet)
    return placeOfKeys(home, keysOfSpot(home, spot))
  }
  #refused({ message, by }: NotTaken, allowed: string | undefined): void {
    const words = by === undefined ? plainMessage(message) : `${by.name} is typing in one of these cells`,
      allows = by === undefined ? /"(\w+)": true/.exec(message)?.[1] : undefined
    if (this.#isLeft) this.#view.refuse(says, words)
    this.#set({ kind: 'refused', message: words, allows: allows === allowed ? undefined : allows })
  }
}
