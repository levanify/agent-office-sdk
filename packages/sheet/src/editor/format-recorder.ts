import { isRefusal, type FileHost, type RawEdit } from '@office/core'
import { Followers } from '@office/draw/editor'
import { captureFormatting } from '../changing/formatting-recipe.ts'
import type { WorkbookReader } from '../model/workbook.ts'

type State =
  | { readonly kind: 'ready'; readonly text: string }
  | { readonly kind: 'recording'; readonly edits: readonly RawEdit[]; readonly message?: string }
type Host = FileHost<WorkbookReader>

export class FormatRecorder {
  readonly followers = new Followers()
  #state: State = { kind: 'ready', text: '' }
  get state(): State {
    return this.#state
  }
  #set(state: State): void {
    this.#state = state
    this.followers.tell('recording')
  }
  readonly start = (): void => {
    this.#set({ kind: 'recording', edits: [] })
  }
  readonly replace = (text: string): void => {
    this.#set({ kind: 'ready', text })
  }
  readonly stop = (): void => {
    if (this.#state.kind !== 'recording') return
    const captured = captureFormatting(this.#state.edits)
    this.replace(isRefusal(captured) ? '' : JSON.stringify(captured, null, 2))
  }
  #accepted(edits: readonly RawEdit[]): void {
    if (this.#state.kind !== 'recording') return
    const all = [...this.#state.edits, ...edits],
      recipe = captureFormatting(all)
    if (isRefusal(recipe)) {
      this.#set({ ...this.#state, message: recipe.message })
      return
    }
    this.#set({ kind: 'recording', edits: all })
  }
  observe(host: Host): Host {
    return {
      view: () => host.view(),
      subscribe: host.subscribe,
      edit: (edits, says, since) => {
        const result = host.edit(edits, says, since)
        if (result === undefined) this.#accepted(edits)
        return result
      },
      canDo: (name) => host.canDo?.(name) ?? true,
      memberDirectory: host.memberDirectory,
      undo: () => host.undo(),
      redo: () => host.redo(),
      begin: (drafting) => host.begin(drafting),
      here: (place) => {
        host.here(place)
      },
      ask: (action, input, reply) => host.ask(action, input, reply),
      sendFile: (file) => host.sendFile(file),
      openFile: (id, place) => {
        host.openFile(id, place)
      },
      forget: (id) => {
        host.forget(id)
      },
    }
  }
}
