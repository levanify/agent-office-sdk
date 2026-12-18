import { takesInWords } from './packages/server/src/actions/takes-in-words.ts'
import { sheet } from './packages/sheet/src/public.ts'
import { deck } from './packages/deck/src/public.ts'
import { doc } from './packages/doc/src/public.ts'
import { readFileSync } from 'node:fs'
const L = '/private/tmp/claude-501/s/267553163435/scratchpad/agent-test/work/log/'
for (const [type, kind, n] of [['sheet', sheet, '006'], ['deck', deck, '033'], ['doc', doc, '058']] as const) {
  const names = JSON.parse(readFileSync(`${L}${n}-in.json`, 'utf8')).place.split(/[\s,]+/)
  const some = kind.edits.filter((e: any) => names.includes(e.name) && e.input), all = kind.edits.filter((e: any) => e.input)
  const size = (list: any[]) => { const { takes, shared } = takesInWords(list.map((e) => ({ name: e.name, takes: e.input }))); return { text: JSON.stringify({ edits: list.map((e) => ({ name: e.name, does: e.says, takes: takes.get(e.name), example: e.example })), shared }), takes, shared } }
  const a = size(some)
  console.log(type, some.length, 'was', readFileSync(`${L}${n}-out.txt`, 'utf8').length, 'now', a.text.length, 'all', all.length, size(all).text.length)
  if (process.argv[2] === type) { for (const [k, v] of a.takes) console.log(k, v); console.log(a.shared) }
}
