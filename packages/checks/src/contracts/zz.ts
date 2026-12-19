import { OpenArtifact } from '@office/core'
import { doc, read, readDocument, writeDocument } from '@office/doc'
import { OfficePackage } from '@office/ooxml'
import { trialsOfDocuments } from './every-edit.ts'
import { players } from './histories.ts'
const { starts, all } = trialsOfDocuments(), ask = { after: undefined, limit: 1e6, role: 'owner', place: undefined } as const
for (const t of all.filter((x) => ['setHeaderFooter', 'addComment'].includes(x.edit.edit))) {
  const f = new OpenArtifact(doc, starts[t.start] ?? new Uint8Array()); f.request([...t.before, t.edit], t.context, players.document.settle)
  const bytes = writeDocument(f.reader, { copy: 'full' }).bytes, back = readDocument(bytes, 'D').doc, p = OfficePackage.open(bytes)
  for (const r of [f.reader, back]) { const c = read(r, { ...ask, what: 'content' }), m = read(r, { ...ask, what: 'comments' }); if (t.edit.edit === 'setHeaderFooter') console.log(JSON.stringify([...('text' in c ? c.text ?? [] : [])].slice(-5))); else console.log(JSON.stringify(m)) }
  if (t.edit.edit === 'addComment') { const x = p.text('word/document.xml') ?? '', i = x.indexOf('commentRangeStart'); console.log(x.slice(i - 300, i + 900)) } else console.log(p.paths.filter((x) => /header|footer/.test(x)), (p.text('word/document.xml') ?? '').match(/<w:(footer|header)Reference[^>]*>/g))
}
