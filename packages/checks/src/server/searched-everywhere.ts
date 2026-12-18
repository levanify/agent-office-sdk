import { readdir, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import type { Place } from './test-office.ts'

const everyTable = async ({ database: { ask } }: Place): Promise<readonly string[]> => (await ask("select tablename as name from pg_tables where schemaname = 'public' order by tablename")).map((row) => String(row['name']))
export async function foundAnywhere(place: Place, words: readonly string[]): Promise<readonly string[]> {
  const found: string[] = [], holds = (text: string): readonly string[] => words.filter((word) => text.toLowerCase().includes(word.toLowerCase()))
  for (const table of await everyTable(place)) {
    const rows = await place.database.ask(`select to_jsonb(t)::text as row from "${table}" t`)
    for (const { row } of rows) for (const word of holds(String(row))) found.push(`${word} in the table ${table}`)
  }
  for (const entry of await readdir(place.folder, { recursive: true, withFileTypes: true })) {
    const at = join(entry.parentPath, entry.name)
    for (const word of holds(at)) found.push(`${word} in the name ${at}`)
    if (entry.isFile()) for (const word of holds((await readFile(at)).toString('latin1'))) found.push(`${word} in the file ${at}`)
  }
  return [...new Set(found)]
}
export async function rowsOf(place: Place, organisation: string): Promise<Readonly<Record<string, number>>> {
  const counted: [string, number][] = []
  for (const row of await place.database.ask("select table_name as name from information_schema.columns where table_schema = 'public' and column_name = 'organisation_id' order by table_name")) {
    const table = String(row['name']), [{ n } = { n: 0 }] = await place.database.ask(`select count(*)::int as n from "${table}" where organisation_id = $1`, [organisation])
    if (Number(n) > 0) counted.push([table, Number(n)])
  }
  return Object.fromEntries(counted)
}
