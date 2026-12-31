import { isRefusal, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  Literal,
  EditText,
  RunId,
  RunUpdate,
  checkUpdates,
  currentRuns,
  type RunState,
} from '../../model/imported-run.ts'

export const editText: Edit<RunState, RunState, 'editText', typeof EditText.Type, RunUpdate> = defineEdit<
  RunState,
  RunState
>()({
  name: 'editText',
  role: 'editor',
  version: 1,
  input: EditText,
  stored: RunUpdate,
  says: 'Replace an imported PDF run range at zero-based offsets, excluding the end, with the same character count and total width',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (source, { revision, runId, start, end, replacement }, context) => {
    const state = currentRuns(source, revision, context)
    if (isRefusal(state)) return state
    const before = state.changes.get(runId) ?? state.runs.get(runId)?.text
    if (before === undefined) return refuse('deleted', 'That editable run no longer exists')
    if (start >= end || end > before.length) return refuse('invalid', 'Choose a nonempty range inside the run')
    if (replacement.length !== end - start)
      return refuse('unsupported', 'Preserve the character count within the selected range')
    return {
      runId,
      before,
      after: Schema.decodeUnknownSync(Literal)(before.slice(0, start) + replacement + before.slice(end)),
    }
  },
  check: (state, change) => checkUpdates(state, [change]),
  touches: (_state, { runId }) => [{ writes: placeOf(runId), what: 'content' }],
  apply: (state, { runId, before, after }) => {
    state.imported?.rewrite([{ runId, before, after }])
    return undoWith(editText, { runId, before: after, after: before })
  },
  example: {
    revision: 0,
    runId: Schema.decodeUnknownSync(RunId)('r_5g0R'),
    start: 0,
    end: 6,
    replacement: Schema.decodeUnknownSync(Literal)('AFTER!'),
  },
})
