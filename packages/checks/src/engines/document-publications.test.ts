import { isRefusal, type Refusal } from '@office/core'
import { documents } from '@office/doc'
import { shelfContext } from '@office/draw'
import { child, everyElement, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const study = {
  key: 'report',
  author: 'A. Ng (ed.)',
  year: 2025,
  title: 'Growth (2024). Results. Q3',
  url: 'https://example.org/publications/3?part=a&lang=de',
  style: 'author-year',
} as const
const host = { context: shelfContext }
function example() {
  const doc = documents.create('References', host)
  done(
    doc.edit([
      { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Sales rose.' }, { paragraph: 'Costs fell.' }] },
    ]),
  )
  done(doc.edit([{ edit: 'setBibliographySource', ...study, citeAt: ['paragraph 1', 'paragraph 2'] }]))
  return doc
}
it('W01 L05 carries canonical publication fields through paragraph inspection and independent DOCX controls [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const doc = example()
  try {
    const first = done(doc.read()).text
    expect(first?.[0]).toMatchObject({ text: 'Sales rose. (A. Ng (ed.), 2025)', citations: ['report'] })
    expect(first?.[1]).toMatchObject({ citations: ['report'] })
    expect(first?.filter((item) => item.text.includes(study.title))).toHaveLength(1)
    expect(first?.at(-1)).toMatchObject({ publications: [study] })
    const { bytes } = done(doc.exportOffice())
    const root = OfficePackage.open(bytes).xml('word/document.xml')
    if (root === undefined) throw Error('Expected a DOCX body')
    const fields = [...everyElement(root)]
      .filter((e) => e.name === 'w:sdt')
      .map((e) => [child(child(e, 'w:sdtPr'), 'w:tag')?.attributes['w:val'], textOf(child(e, 'w:sdtContent'))])
    for (const [name, value] of [
      ['author', study.author],
      ['year', '2025'],
      ['title', study.title],
      ['url', study.url],
    ]) {
      expect(fields).toContainEqual(['ao-publication-' + name, value])
    }
    const copy = done(documents.importOffice(bytes, 'Study.docx', host))
    try {
      expect(done(copy.read()).text?.at(-1)).toMatchObject({ publications: [study] })
      const revised = { ...study, title: 'Revised title', author: 'R. Lee', style: 'key' } as const
      done(copy.edit([{ edit: 'setBibliographySource', ...revised, citeAt: ['paragraph 1'] }]))
      const lines = done(copy.read()).text
      expect(lines?.map((item) => item.text)).toEqual([
        'Sales rose. [report]',
        'Costs fell. [report]',
        'References',
        '[report] R. Lee (2025). Revised title. ' + study.url,
      ])
      expect(lines?.at(-1)).toMatchObject({ publications: [revised] })
      done(copy.undo())
      expect(done(copy.read()).text?.at(-1)).toMatchObject({ publications: [study] })
    } finally {
      copy.dispose()
    }
  } finally {
    doc.dispose()
  }
})
it('W01 L05 removes one cited publication across paragraphs while retaining a second source and unrelated words [cap:DO-49] [cap:CMD-DOCUMENT-SET-BIBLIOGRAPHY-SOURCE]', () => {
  const doc = example()
  try {
    done(
      doc.edit([
        {
          edit: 'setBibliographySource',
          key: 'audit',
          author: 'N. Rao',
          title: 'Audit',
          year: 2026,
          style: 'key',
          citeAt: ['paragraph 1'],
        },
      ]),
    )
    const before = done(doc.read()).text
    const remove = { edit: 'setBibliographySource', key: 'report', remove: true } as const
    const change = doc.edit([remove])
    expect(change).not.toHaveProperty('refused')
    const after = done(doc.read()).text
    expect(after?.map((item) => item.text)).toEqual([
      'Sales rose. [audit]',
      'Costs fell.',
      'References',
      '[audit] N. Rao (2026). Audit',
    ])
    expect(after?.[0]).toMatchObject({ citations: ['audit'] })
    expect(after?.at(-1)).toMatchObject({ publications: [{ key: 'audit', title: 'Audit' }] })
    const revision = doc.revision
    expect(doc.edit([{ edit: 'setText', at: 'paragraph 1', text: 'Wrong' }, remove])).toHaveProperty('refused')
    expect(doc.revision).toBe(revision)
    expect(done(doc.read()).text).toEqual(after)
    done(doc.undo())
    expect(done(doc.read()).text).toEqual(before)
    done(doc.redo())
    expect(done(doc.read()).text).toEqual(after)
    const copy = done(documents.importOffice(done(doc.exportOffice()).bytes, 'One.docx', host))
    try {
      done(copy.edit([{ ...remove, key: 'audit' }]))
      expect(done(copy.read()).text?.map((item) => item.text)).toEqual(['Sales rose.', 'Costs fell.'])
      done(copy.undo())
      expect(done(copy.read()).text?.map((item) => item.text)).toEqual(after?.map((item) => item.text))
    } finally {
      copy.dispose()
    }
  } finally {
    doc.dispose()
  }
})
