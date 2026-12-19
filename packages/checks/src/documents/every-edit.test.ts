import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { editsOfExample } from './edit-cases.ts'
import { runEdits } from './run-edits.ts'
import { leftUnsaid } from './said-and-done.ts'
import { contextFrom, sampleDocument } from './sample-document.ts'
import { trackedDocument } from './tracked-document.ts'

describe('every edit of a document', () => {
  const start = sampleDocument(), tracked = trackedDocument()
  it.each(doc.edits.map((e) => [e.name, e] as const))('W01 %s happens, is undone to the same file, happens again, and is the same on another copy, and names every place that it makes, changes or removes', (name, edit) => {
    const from = name === 'reviewChanges' ? tracked : start, ran = runEdits(from, editsOfExample(name, edit.example), contextFrom('e'))
    expect(ran).toMatchObject({ wrong: undefined })
    expect('refused' in ran ? ['refused'] : leftUnsaid(doc.open(from), doc.open(ran.after), ran.recorded)).toEqual([])
  })
})
