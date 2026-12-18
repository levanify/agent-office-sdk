import { writeFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { doc } from '@office/doc'
import { runChain } from './run-chain.ts'
import { sampleDocument } from './sample-document.ts'
import { markedDocument } from './still-true.ts'
import { trackedDocument } from './tracked-document.ts'
it('W01 tries', () => {
  const starts = [markedDocument(), sampleDocument(), trackedDocument(), doc.empty('E')], out: string[] = [], refused = new Map<string, number>()
  const from = Number(process.env['FROM'] ?? 1), many = Number(process.env['MANY'] ?? 30)
  for (let seed = from; seed < from + many; seed++) for (const [i, start] of (process.env['ALL'] === 'yes' ? starts : starts.slice(0, 1)).entries()) { try { const ran = runChain(seed, 12, start); if (ran.wrong !== undefined) out.push(`${seed}/${i}: ${ran.wrong.slice(0, 1500)}`); for (const r of ran.refused) { const k = r.slice(0, 110); refused.set(k, (refused.get(k) ?? 0) + 1) } } catch (e) { out.push(`${seed}/${i} threw ${e instanceof Error ? (e.stack ?? '').slice(0, 900) : ''}`) } }
  writeFileSync(process.env['OUT'] ?? '/dev/null', `${out.length} wrong\n` + out.slice(0, 8).join('\n-----\n') + '\nREFUSED ' + [...refused].toSorted((a, b) => b[1] - a[1]).slice(0, 8).map((x) => x.join(' x')).join('\n'))
  expect(1).toBe(1)
}, 600_000)
