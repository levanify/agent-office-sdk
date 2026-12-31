import { taking, readAs, refuse, type Refusal } from '@office/core'
import { Result, Schema } from 'effect'
import type { Plot } from './advanced.ts'

const style = taking({
  label: Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
  color: Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)),
})
type Style = typeof style.Type
interface Change {
  readonly id: string
  readonly before: Style | undefined
  readonly after: Style | undefined
}
const palette: readonly string[] = ['#116347', '#547ac4', '#ba641a', '#76508f']
export class MarkStyles {
  readonly #styles = new Map<string, Style>()
  #undo: Change[] = []
  #redo: Change[] = []
  get canUndo() {
    return this.#undo.length > 0
  }
  get canRedo() {
    return this.#redo.length > 0
  }
  appearance(mark: Plot['marks'][number]): Style {
    return (
      this.#styles.get(mark.id) ?? {
        label: mark.label,
        color: mark.value < 0 ? '#b24a39' : (palette[mark.series % palette.length] ?? '#116347'),
      }
    )
  }
  retain(plan: Plot | undefined) {
    const ids = new Set(plan?.marks.map((mark) => mark.id))
    for (const id of this.#styles.keys()) if (!ids.has(id)) this.#styles.delete(id)
    this.#undo = this.#undo.filter((change) => ids.has(change.id))
    this.#redo = this.#redo.filter((change) => ids.has(change.id))
  }
  edit(plan: Plot, id: string, input: Style | undefined): Refusal | undefined {
    if (!plan.marks.some((mark) => mark.id === id)) return refuse('deleted', 'Select a visible chart mark.')
    const parsed = readAs(Schema.optional(style), input)
    if (Result.isFailure(parsed)) return refuse('invalid', 'Use a label of 1–255 characters and a six-digit hex color.')
    const before = this.#styles.get(id),
      after = parsed.success
    if (before?.label === after?.label && before?.color === after?.color) return undefined
    this.#undo.push({ id, before, after })
    this.#redo.length = 0
    this.#apply(id, after)
    return undefined
  }
  undo() {
    const change = this.#undo.pop()
    if (!change) return
    this.#apply(change.id, change.before)
    this.#redo.push(change)
  }
  redo() {
    const change = this.#redo.pop()
    if (!change) return
    this.#apply(change.id, change.after)
    this.#undo.push(change)
  }
  #apply(id: string, value: Style | undefined) {
    if (value) this.#styles.set(id, value)
    else this.#styles.delete(id)
  }
}
