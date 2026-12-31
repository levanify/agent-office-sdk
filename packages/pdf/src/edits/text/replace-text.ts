import { isRefusal, defineEdit, each, placeOf, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import { RunId, checkUpdates, currentRuns, type RunState } from '../../model/imported-run.ts'
import { Batch, ReplacePlan, resolveBatch } from '../../model/replacement.ts'

export const replaceText: Edit<RunState, RunState, 'replaceText', typeof ReplacePlan.Type, Batch> = defineEdit<
  RunState,
  RunState
>()({
  name: 'replaceText',
  role: 'editor',
  version: 1,
  input: ReplacePlan,
  stored: Batch,
  says: 'Replace reviewed next or all hits in eligible imported PDF runs, preserving each advance and font',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (source, request, context) => {
    const state = currentRuns(source, request.revision, context)
    return isRefusal(state) ? state : resolveBatch(state, request)
  },
  check: checkUpdates,
  touches: (_state, changes) => each(changes, ({ runId }) => ({ writes: placeOf(runId), what: 'content' })),
  apply: (state, changes) => {
    state.imported?.rewrite(changes)
    return undoWith(
      replaceText,
      each(changes, ({ runId, before, after }) => ({ runId, before: after, after: before })),
    )
  },
  example: {
    revision: 0,
    query: 'A',
    replacement: 'B',
    policy: 'next',
    scope: 'imported',
    hits: [
      {
        runId: Schema.decodeUnknownSync(RunId)('r_5g0R'),
        page: 1,
        start: 0,
        end: 1,
        text: 'A',
        font: 'Courier',
        size: 10,
        advance: 6,
        quads: [[20, 52, 26, 52, 26, 62, 20, 62]],
      },
    ],
  },
})
