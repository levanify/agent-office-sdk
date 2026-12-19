import { appendFile, mkdir, readFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { z } from 'zod'
import { onceConnected } from '../store/db/connected.ts'
import { Announced, lackingIn } from '../contract/announced.ts'
import { CannotStart } from './cannot-start.ts'

const mostNamed = 5
const lacksSaid = (lacks: readonly string[]): string =>
  `This version lacks what was announced to customers already: ${lacks.slice(0, mostNamed).join(', ')}${lacks.length > mostNamed ? ` and ${lacks.length - mostNamed} more` : ''}. Start a version that has it. Nothing in the files was changed`
export type Promises = ReadonlyMap<string, string>
export interface PromisePlace { readonly owner: string; readonly beside: string }
const Row = z.object({ name: z.string(), announced_on: z.string() })
const orNothing = (error: unknown): string => { if (typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT') return ''; throw error }
const inLine = (line: string): readonly (readonly [string, string])[] => { const [on = '', name = ''] = line.split('\t'); return name === '' ? [] : [[name, on]] }

export const ownList = async (): Promise<Announced> => Announced.parse(JSON.parse(await readFile(new URL('../contract/announced.json', import.meta.url), 'utf8')))
const inDatabase = (owner: string): Promise<Promises> => onceConnected(owner, async (client) => new Map(z.array(Row).parse((await client.query('select name, announced_on from announced')).rows).map((r) => [r.name, r.announced_on])))
const inFile = async (beside: string): Promise<Promises> => new Map((await readFile(beside, 'utf8').catch(orNothing)).split('\n').flatMap(inLine))
export async function promisesAt({ owner, beside }: PromisePlace, { announced }: Announced): Promise<Promises> { return new Map([...Object.entries(announced), ...await inFile(beside), ...await inDatabase(owner)]) }

export function mustKeep(promises: Promises, able: readonly string[]): void {
  const lacking = lackingIn(promises.keys(), able)
  if (lacking.length > 0) throw new CannotStart(lacksSaid(lacking), { cause: lacking })
}
export async function writeDown({ owner, beside }: PromisePlace, promises: Promises): Promise<void> {
  if (promises.size === 0) return
  const before = await readFile(beside, 'utf8').catch(orNothing), known = new Map(before.split('\n').flatMap(inLine)), fresh = [...promises].filter(([name]) => !known.has(name))
  if (fresh.length > 0) {
    await mkdir(dirname(beside), { recursive: true })
    await appendFile(beside, `${before === '' || before.endsWith('\n') ? '' : '\n'}${fresh.map(([name, on]) => `${on}\t${name}`).join('\n')}\n`, { flush: true })
  }
  await onceConnected(owner, (client) => client.query({ text: 'insert into announced (name, announced_on) select * from unnest($1::text[], $2::text[]) on conflict do nothing', values: [[...promises.keys()], [...promises.values()]] }))
}
