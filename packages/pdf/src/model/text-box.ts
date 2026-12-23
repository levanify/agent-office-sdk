import { Amount, lastingText, record, refuse, type Context } from '@office/core'
import { z } from 'zod'
import { rows } from './text-flow.ts'
import { Styles, sameStyles, validStyles } from './text-style.ts'
import { Target } from './outline.ts'

const offset = z.pipe(z.int().nonnegative(), Amount),
  length = z.pipe(z.int().positive(), Amount)
export const Frame = record({ x: offset, y: offset, width: length, height: length })
const box = Frame
const size = z.pipe(z.int().positive().max(144), Amount)
export const StoryText = lastingText('PdfStory', 4096, /^[ -~\n]+$/).refine(
  (value) => value.trim() !== '' && value.split('\n', 129).length <= 128,
)
const insert = z.strictObject({ page: z.int().positive(), box, size, text: StoryText })
const replace = z.strictObject({ id: Target, text: StoryText })
const revision = z.int().nonnegative()
const bounds = z.strictObject({ id: Target, box, fit: z.enum(['strict', 'wrap']) })
export const SetTextBounds = bounds.extend({ revision }).readonly()
export type SetTextBounds = z.input<typeof SetTextBounds>
export const SetTextBox = z.union([insert.extend({ revision }).readonly(), replace.extend({ revision }).readonly()])
export type SetTextBox = z.input<typeof SetTextBox>
export const Story = record({
  box,
  size,
  text: StoryText,
  fit: z.literal('wrap').optional(),
  styles: Styles.optional(),
}).refine(validStyles)
export type Story = z.infer<typeof Story>
export const BoxUpdate = record({ id: Target, before: Story.nullable(), after: Story.nullable() })
export type BoxUpdate = z.infer<typeof BoxUpdate>
type Id = z.infer<typeof Target>
interface Space {
  readonly width: number
  readonly height: number
}
export type Stories = ReadonlyMap<Id, Story>
export interface TextReader {
  readonly targets: readonly Id[]
  readonly slots: ReadonlyMap<Id, Space>
  readonly stories: Stories
}
export interface BoxReader extends TextReader {
  readonly hasImages: (id: Id) => boolean
}
export interface TextWriter extends BoxReader {
  readonly changeBox: (update: BoxUpdate) => void
}
export interface StoryState {
  readonly managed?: TextWriter & { readonly supports?: (change: BoxUpdate) => boolean }
}
export function forWriting({ managed }: StoryState, revision: number, context: Context) {
  if (managed === undefined) {
    context.leaveToServer?.()
    return refuse('invalid', 'Use the original PDF to edit text')
  }
  if (revision !== context.baseRevision) return refuse('changed_since', 'Use the revision of the PDF you read')
  return managed
}
export function writable(state: NonNullable<StoryState['managed']>, change: BoxUpdate) {
  return state.supports?.(change) === false ? refuse('unsupported', 'This PDF cannot save the text safely') : undefined
}
export interface TextBox extends Story {
  readonly id: Id
  readonly page: number
  readonly font: 'Courier'
  readonly lines: readonly { readonly start: number; readonly baseline: number; readonly width: number }[]
}

export function fits(space: Space, story: Story): boolean {
  const { box: frame, size: points } = story,
    lines = rows(story)
  return (
    lines.length <= 128 &&
    frame.x + frame.width <= space.width &&
    frame.y + frame.height <= space.height &&
    (5 + 6 * (lines.length - 1)) * points <= frame.height * 5 &&
    lines.every(({ start, end }) => (end - start) * 3 * points <= frame.width * 5)
  )
}

export function sameStory(a: Story | null, b: Story | null): boolean {
  return (
    a === b ||
    (a !== null &&
      b !== null &&
      a.text === b.text &&
      a.size === b.size &&
      a.fit === b.fit &&
      sameStyles(a, b) &&
      a.box.x === b.box.x &&
      a.box.y === b.box.y &&
      a.box.width === b.box.width &&
      a.box.height === b.box.height)
  )
}

export const baseline = (story: Story, line: number) => story.box.y + ((4 + line * 6) * story.size) / 5
export const advance = (story: Story, count: number) => (count * story.size * 3) / 5

export function textBoxes({ targets, stories }: TextReader): readonly TextBox[] {
  const output: TextBox[] = []
  for (const [index, id] of targets.entries()) {
    const story = stories.get(id)
    if (story === undefined) continue
    const lines = rows(story).map(({ start, end }, i) => ({
      start,
      baseline: baseline(story, i),
      width: advance(story, end - start),
    }))
    output.push({ ...story, id, page: index + 1, font: 'Courier', lines })
  }
  return output
}
