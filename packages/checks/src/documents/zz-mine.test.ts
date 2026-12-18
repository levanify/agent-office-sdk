import { readFileSync, writeFileSync } from 'node:fs'
import { it } from 'vitest'
import { OpenArtifact } from '@office/core'
import { doc, type Doc, type DocReader } from '@office/doc'
import { contextFrom, did } from './sample-document.ts'
it('W01 tries', () => {
  const out: string[] = []
  for (const [seed, edit] of [[162, { edit: 'replaceText', find: ' ', replacement: '', matchCase: true, wholeWords: false, linksMayGo: true }], [83, { edit: 'addFootnote', at: 'paragraph 7', offset: 6, text: 'x' }]] as const) {
    const bytes = readFileSync(`${process.env['IN']}-${seed}.docx`), file = new OpenArtifact<DocReader, Doc>(doc, new Uint8Array(bytes)), ids = (d: DocReader): string => d.stories.map((s) => `${s.path} ${s.id}`).join(' | ')
    out.push(`START ${seed} ${ids(file.reader)}`)
    const done = did(file, [edit], contextFrom('z')); out.push(`AFTER ${ids(file.reader)}`, JSON.stringify(done.undo), JSON.stringify(done.edits))
    const b = file.accept(done.undo, undefined, {}, 'undo'); out.push('UNDO ' + ('refusal' in b ? JSON.stringify(b) : `${JSON.stringify(b.before)}\n EDITS ${JSON.stringify(b.edits)}\n${ids(file.reader)}`))
  }
  writeFileSync(process.env['OUT'] ?? '/dev/null', out.join('\n'))
}, 600_000)
