import { writeFileSync } from 'node:fs'
import { it } from 'vitest'
import { doc } from '@office/doc'
import { runChain } from './run-chain.ts'
import { sampleDocument } from './sample-document.ts'
import { markedDocument } from './still-true.ts'
import { trackedDocument } from './tracked-document.ts'
it('W01 tries', () => {
  const starts = [sampleDocument(), trackedDocument(), doc.empty('Empty'), markedDocument()], out: string[] = [], say = (): void => { writeFileSync(process.env['OUT'] ?? '/dev/null', out.join('\n------\n')) }
  const seeds = (process.env['SEEDS'] ?? '').split(',').flatMap((x) => { const [a = 0, b = a] = x.split('-').map(Number); return Array.from({ length: b - a + 1 }, (_, i) => a + i) }), length = Number(process.env['LENGTH'] ?? 15)
  let steps = 0
  for (const seed of seeds) { try { const ran = runChain(seed, length, starts[seed % 4] ?? new Uint8Array()); steps += ran.steps; if (ran.wrong !== undefined) out.push(`${seed}: ${ran.wrong}`) } catch (e) { out.push(`${seed} threw: ${e instanceof Error ? e.stack : ''}`) } say() }
  out.push(`DONE ${seeds.length} chains, ${steps} steps`); say()
}, 3_600_000)
