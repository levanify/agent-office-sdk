import { basicFrameEngine, board, frameEngine, presentationFrameEngine } from '@office/board'
import {
  isRefusal,
  LocalSession,
  OpenArtifact,
  refuse,
  type ArtifactType,
  type RawEdit,
  type Refusal,
} from '@office/core'
import { deck } from '@office/deck'
import { doc } from '@office/doc'
import { sheet } from '@office/sheet'
import { records } from '@office/table'
import { expect, it } from 'vitest'
import { trialsOfSheets, trialsOfDecks, trialsOfDocuments, type Trial, type Trials } from './every-edit.ts'
import { editCounts } from './edit-counts.data.ts'
import { examples, frame, table } from './atomic-examples.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function exercise<R, W extends R>(
  type: ArtifactType<string, R, W>,
  start: Uint8Array,
  prefix: RawEdit,
  { before, edit, context, guard }: Trial,
) {
  const prepared = new OpenArtifact(type, start)
  if (before.length > 0) {
    const setup = prepared.request(before, context, { now: context.now, fresh: 'no' })
    if ('refusal' in setup) throw new Error('setup ' + setup.index + ' ' + setup.refusal.message)
  }
  const events: number[] = []
  let stop = -1,
    observed = ''
  const session: LocalSession<R, W, RawEdit> = new LocalSession(type, prepared.save(), {
    context: () => context,
    guard: {
      ...guard,
      allow: (_touches, command, index) => {
        if (index !== stop) return undefined
        if (Buffer.from(value(session.save())).equals(initial)) throw new Error('prefix never applied')
        observed = command
        return refuse('locked', command)
      },
    },
  })
  const bytes = () => Buffer.from(value(session.save()))
  const initial = bytes()
  session.onChange((event) => events.push(event.revision))
  value(session.editAt(0, [prefix]))
  const once = bytes()
  if (once.equals(initial)) throw new Error('unchanged prefix')
  value(session.undo())
  if (!bytes().equals(initial)) throw new Error('prefix undo')
  for (const position of [1, 2, -1]) {
    stop = position
    observed = ''
    const batch =
      position === 1
        ? [prefix, edit]
        : position === 2
          ? [prefix, edit, prefix]
          : [prefix, { ...edit, unrecognizedInput: true }]
    const answer = session.editAt(2, batch)
    if (!isRefusal(answer)) throw new Error('accepted ' + position)
    if (position === -1) {
      if (answer.refused !== 'invalid') throw new Error('invalid input: ' + answer.message)
    } else if (answer.refused !== 'locked' || observed !== (position === 1 ? edit.edit : prefix.edit))
      throw new Error('stop ' + position + ': ' + answer.message)
    if (!bytes().equals(initial)) throw new Error('changed snapshot at stop ' + position)
    if (session.revision !== 2 || events.join(',') !== '1,2') throw new Error('published failed batch')
  }
  if (!isRefusal(session.undo())) throw new Error('added undo')
  value(session.redo())
  if (!bytes().equals(once)) throw new Error('lost previous redo')
  value(session.undo())
  if (!bytes().equals(initial) || events.join(',') !== '1,2,3,4') throw new Error('wrong history')
  session.dispose()
}

function verify<R, W extends R>(type: ArtifactType<string, R, W>, trials: Trials, prefix: RawEdit) {
  let exercised = 0
  const first = new Map<string, Trial>()
  for (const attempt of trials.all) if (!first.has(attempt.edit.edit)) first.set(attempt.edit.edit, attempt)
  for (const { name } of type.edits) {
    const trial = first.get(name)
    const start = trial === undefined ? undefined : trials.starts[trial.start]
    if (trial === undefined || start === undefined) throw new Error('Missing ' + name)
    try {
      exercise(type, start, prefix, trial)
      exercised++
    } catch (error) {
      throw new Error(name, { cause: error })
    }
  }
  return exercised
}
const rename = { edit: 'rename', title: 'Pending revision' }
it('A08 restores bytes and history on each spreadsheet batch refusal [cap:SDK-LOCAL-BATCH]', () => {
  expect(verify(sheet, trialsOfSheets(), rename)).toBe(editCounts.spreadsheet)
}, 120000)
it('A08 restores bytes and history on each presentation batch refusal [cap:SDK-LOCAL-BATCH]', () => {
  expect(verify(deck, trialsOfDecks(), rename)).toBe(editCounts.deck)
}, 120000)
it('A08 restores bytes and history on each document batch refusal [cap:SDK-LOCAL-BATCH]', () => {
  expect(verify(doc, trialsOfDocuments(), rename)).toBe(editCounts.document)
}, 120000)
it('A08 restores bytes and history on every Board batch refusal including the frame provider [cap:SDK-LOCAL-BATCH]', () => {
  expect(verify(board, examples(board), frame)).toBe(33)
  expect(verify(basicFrameEngine, examples(basicFrameEngine), frame)).toBe(5)
  expect(verify(frameEngine, examples(frameEngine), frame)).toBe(8)
  expect(verify(presentationFrameEngine, examples(presentationFrameEngine), frame)).toBe(10)
})
it('A08 restores bytes and history on each Records batch refusal [cap:SDK-LOCAL-BATCH]', () => {
  expect(verify(records, examples(records), table)).toBe(21)
})
