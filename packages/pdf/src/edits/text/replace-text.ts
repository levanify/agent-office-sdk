import { defineEdit, each, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { RunId, checkRun, type RunReader, type RunWriter } from '../../model/imported-run.ts'
import { Batch, ReplaceChange, resolveBatch } from '../../model/replacement.ts'

export const replaceText: Edit<RunReader, RunWriter, 'replaceText', z.infer<typeof ReplaceChange>, Batch> = defineEdit<RunReader, RunWriter>()({
  name: 'replaceText', role: 'editor', version: 1, input: ReplaceChange, stored: Batch,
  says: 'Replace reviewed next or all hits in eligible imported PDF runs, preserving each advance and font',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: resolveBatch,
  check: (state, changes) => {
    const seen = new Set<RunId>()
    for (const change of changes) {
      if (seen.has(change.runId)) return refuse('invalid', 'Group all replacements in each run')
      seen.add(change.runId)
      const failure = checkRun(state, change)
      if (failure !== undefined) return failure
    }
    return undefined
  },
  touches: (_state, changes) => each(changes, ({ runId }) => ({ writes: placeOf(runId), what: 'content' })),
  apply: (state, changes) => {
    for (const change of changes) state.rewrite(change)
    return undoWith(replaceText, each(changes, ({ runId, before, after }) => ({ runId, before: after, after: before })))
  },
  example: {
    query: 'A', replacement: 'B', policy: 'next', scope: 'imported',
    hits: [{ runId: RunId.parse('r_5g0R'), page: 1, start: 0, end: 1, text: 'A', font: 'Courier', size: 10, advance: 6, quads: [[20, 52, 26, 52, 26, 62, 20, 62]] }],
  },
})
