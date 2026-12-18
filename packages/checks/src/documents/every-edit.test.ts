import { doc } from '@office/doc'
import { describe, expect, it } from 'vitest'
import { editsOfExample } from './edit-cases.ts'
import { runEdits } from './run-edits.ts'
import { contextFrom, sampleDocument } from './sample-document.ts'
import { trackedDocument } from './tracked-document.ts'

describe('every edit of a document', () => {
  const start = sampleDocument(), tracked = trackedDocument()
  it.each(doc.edits.map((e) => [e.name, e] as const))('W01 %s happens, is undone to the same file, happens again, and is the same on another copy', (name, edit) => {
    const ran = runEdits(name === 'reviewChanges' ? tracked : start, editsOfExample(name, edit.example), contextFrom('e'))
    expect(ran).toMatchObject({ wrong: undefined })
  })
})
