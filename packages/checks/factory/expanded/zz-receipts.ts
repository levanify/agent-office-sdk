import { verifyProofs } from './proof.ts'
import { readFileSync, writeFileSync } from 'node:fs'
const claims = JSON.parse(readFileSync('docs/coverage/claims.json', 'utf8')), native = JSON.parse(readFileSync('docs/coverage/native-history.json', 'utf8')), bad: any[] = []
const all = claims.flatMap((c: any) => c.receipts.map((r: any) => ({ c, r })))
for (let i = 0; i < all.length; i += 16) await Promise.all(all.slice(i, i + 16).map(async ({ c, r }: any) => { try { await verifyProofs(process.cwd(), [{ ...c, receipts: [r] }], {} as never) } catch (e) { bad.push({ id: c.id, kind: r.kind, path: r.report.path, error: String((e as Error).message ?? e).slice(0, 200) }) } }))
writeFileSync('.local/bad-receipts.json', JSON.stringify(bad, null, 1))
console.log(all.length, 'receipts', bad.length, 'rejected')
