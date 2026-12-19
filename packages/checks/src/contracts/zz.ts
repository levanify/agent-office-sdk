import { OpenArtifact, Recorded } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { sheet } from '@office/sheet'
import { trialsOfSheets } from './every-edit.ts'
import { players } from './histories.ts'
const { starts: [start = new Uint8Array()], all } = trialsOfSheets(), dec = new TextDecoder(), settle = players.spreadsheet.settle
function diff(label: string, x: Uint8Array, y: Uint8Array) {
  const a = unpackFiles(x), b = unpackFiles(y)
  for (const [k, v] of a) { const s = dec.decode(v), t = dec.decode(b.get(k) ?? new Uint8Array()); if (s === t) continue; let i = 0; while (s[i] === t[i]) i++; console.log(label, k, '\n   ', JSON.stringify(s.slice(Math.max(0, i - 150), i + 160)), '\n   ', JSON.stringify(t.slice(Math.max(0, i - 150), i + 160))) }
}
const seen = new Set<string>()
for (const t of all) {
  if (!['setSize', 'setTable', 'setFilter', 'copySheet', 'setHyperlink', 'setStyle', 'linkTo', 'updateLinks'].includes(t.edit.edit)) continue
  const file = new OpenArtifact(sheet, start); file.request(t.before, t.context, settle); const was = file.save(), done = file.request([t.edit], t.context, settle); if ('refusal' in done) continue
  const after = file.save(), again = sheet.save(new OpenArtifact(sheet, after).reader)
  if (!seen.has(`a${t.edit.edit}`) && Buffer.compare(after, again) !== 0) { seen.add(`a${t.edit.edit}`); diff(`REOPEN ${t.edit.edit}`, after, again) }
  const copy = new OpenArtifact(sheet, was), r = Recorded.parse(JSON.parse(JSON.stringify(done))); copy.replay(r); copy.takeBack(r)
  if (!seen.has(`b${t.edit.edit}`) && Buffer.compare(copy.save(), was) !== 0) { seen.add(`b${t.edit.edit}`); diff(`BACK ${t.edit.edit}`, was, copy.save()) }
  file.takeBack(done); if (Buffer.compare(file.save(), was) !== 0) console.log('ALSO IN PLACE', t.edit.edit)
}
