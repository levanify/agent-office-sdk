import { readAs, actions, isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { child, childrenOf, element, OfficePackage, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { Result, Schema } from 'effect'
function done<T>(v: T | Refusal): T {
  if (isRefusal(v)) throw Error(v.message)
  return v
}
const host = { context: shelfContext }
const edit = 'setSubjectIndex'
const levels = ['Income', 'Retail']
function setup() {
  const file = documents.create('Subjects', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'First' }, { paragraph: 'Next' }] }]))
  return file
}
it('W06 T12 exposes subject mark identities, sorting and destination links through both typed reads [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const file = setup()
  try {
    const prior = done(file.read()).text
    const mark = { edit, at: 'paragraph 1', levels, collation: 'sv' } as const
    done(file.edit([mark]))
    const marked = done(file.read()).text
    expect(marked?.[0]).toMatchObject({ text: 'First', subjectMarks: [{ levels }] })
    const link = Schema.decodeUnknownSync(
      Schema.Struct({ subjectMarks: Schema.Array(Schema.Struct({ name: Schema.String })) }),
    )(marked?.[0]).subjectMarks[0]?.name
    expect(link).toMatch(/^_Idx/)
    expect(marked?.[2]).toMatchObject({ subjectCollation: 'sv' })
    expect(marked?.[3]).toMatchObject({ subjectEntry: { label: 'Income › Retail', destinations: [link] } })
    expect(done(file.read({ what: 'object', place: 'paragraph 1' })).objects?.[0]).toMatchObject({
      subjectMarks: [{ levels, name: link }],
    })
    const { objects, text } = actions.fetch.reply.schema.fields
    for (const schema of [text, objects]) {
      expect(Result.isSuccess(readAs(schema, marked))).toBe(true)
      expect(Result.isSuccess(readAs(schema, [{ ...marked?.[0], subjectMarks: [{ levels: [], name: link }] }]))).toBe(
        false,
      )
    }
    const revision = file.revision
    for (const failure of [
      mark,
      { edit, at: 'paragraph 1' },
      { edit, levels },
      { edit, levels: ['A:B'], at: 'paragraph 1' },
      { edit, at: 'paragraph 1', levels: ['Missing'], remove: true },
      { edit, at: 'paragraph 3', levels: ['Heading'] },
      { edit, at: 'paragraph 4', levels: ['Generated'] },
    ] as const) {
      expect(file.edit([{ edit: 'setText', at: 'paragraph 2', text: 'Wrong' }, failure])).toHaveProperty(
        'refused',
        'invalid',
      )
      expect(file.revision).toBe(revision)
      expect(done(file.read()).text).toEqual(marked)
    }
    done(file.undo())
    expect(done(file.read()).text).toEqual(prior)
    done(file.redo())
    expect(done(file.read()).text).toEqual(marked)
    expect(file.editAt(revision, [{ edit, remove: true }])).toHaveProperty('refused', 'changed_since')
    done(file.edit([{ edit, at: 'paragraph 1', levels, remove: true }]))
    expect(done(file.read()).text).toEqual(prior)
  } finally {
    file.dispose()
  }
})
it('W06 W09 refuses to overwrite a Word annotation beside a generated line during refresh or removal [cap:DO-50] [cap:CMD-DOCUMENT-SET-SUBJECT-INDEX]', () => {
  const file = setup()
  try {
    done(file.edit([{ edit, at: 'paragraph 1', levels }]))
    const pack = OfficePackage.open(done(file.exportOffice()).bytes),
      main = 'word/document.xml',
      root = pack.xml(main)
    const body = child(root, 'w:body'),
      last = childrenOf(body, 'w:p').at(-1)
    if (root === undefined || body === undefined || last === undefined) throw Error('No index')
    const annotation = element('w:r', {}, [element('w:t', {}, ['Other words'])])
    const changed = withChildren(last, [...last.children, annotation])
    const bodyWithNote = withChildren(
      body,
      body.children.map((c) => (c === last ? changed : c)),
    )
    pack.setXml(
      main,
      withChildren(
        root,
        root.children.map((c) => (c === body ? bodyWithNote : c)),
      ),
    )
    const copy = done(documents.importOffice(pack.save(), 'Edited.docx', host))
    try {
      const before = done(copy.read()).text
      expect(before?.at(-1)?.text).toContain('Other words')
      expect(copy.edit([{ edit }])).toHaveProperty('refused', 'invalid')
      expect(copy.edit([{ edit, remove: true }])).toHaveProperty('refused', 'invalid')
      expect(done(copy.read()).text).toEqual(before)
    } finally {
      copy.dispose()
    }
  } finally {
    file.dispose()
  }
})
