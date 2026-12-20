import { defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { Literal, RunChange, RunId, RunUpdate, width, type RunReader, type RunWriter } from '../../model/imported-run.ts'

export const editText: Edit<RunReader, RunWriter, 'editText', z.infer<typeof RunChange>, RunUpdate> = defineEdit<RunReader, RunWriter>()({
  name: 'editText', role: 'editor', version: 1, input: RunChange, stored: RunUpdate,
  says: 'Replace an imported PDF run range at zero-based offsets, excluding the end, with the same character count and total width',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (state, { runId, start, end, replacement }) => {
    const before = state.changes.get(runId) ?? state.runs.get(runId)?.text
    if (before === undefined) return refuse('deleted', 'That editable run no longer exists')
    if (start >= end || end > before.length) return refuse('invalid', 'Choose a nonempty range inside the run')
    if (replacement.length !== end - start) return refuse('unsupported', 'Preserve the character count within the selected range')
    return { runId, before, after: Literal.parse(before.slice(0, start) + replacement + before.slice(end)) }
  },
  check: (state, { runId, before, after }) => {
    const run = state.runs.get(runId)
    if (run === undefined) return refuse('deleted', 'That editable run no longer exists')
    if ((state.changes.get(runId) ?? run.text) !== before) return refuse('changed_since', 'The imported text changed')
    const total = width(run, after)
    if (after.length !== before.length || total === undefined || total !== width(run, before)) return refuse('unsupported', 'Use mapped characters with the same total advance')
    return undefined
  },
  touches: (_state, { runId }) => [{ writes: placeOf(runId), what: 'content' }],
  apply: (state, { runId, before, after }) => {
    state.rewrite({ runId, before, after })
    return undoWith(editText, { runId, before: after, after: before })
  },
  example: { runId: RunId.parse('r_5g0R'), start: 0, end: 6, replacement: Literal.parse('AFTER!') },
})
