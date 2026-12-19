import { randomBytes } from 'node:crypto'
import { z } from 'zod'
import { migrate } from './migrate.ts'
import { openPool } from './open-pool.ts'

const Row = z.record(z.string(), z.unknown())
export interface ScratchDatabase {
  readonly owner: string
  readonly password: string
  readonly ask: (text: string, values?: readonly unknown[]) => Promise<readonly z.infer<typeof Row>[]>
  readonly drop: () => Promise<void>
}
export async function scratchDatabase(owner: string, password: string, report: (error: unknown) => void): Promise<ScratchDatabase> {
  const name = `test_${randomBytes(6).toString('hex')}`, general = openPool({ connectionString: owner, max: 1 }, report), address = new URL(owner)
  address.pathname = `/${name}`
  await general.query({ text: `create database ${name}` })
  await migrate(address.toString(), password)
  const pool = openPool({ connectionString: address.toString(), max: 2 }, report)
  return {
    owner: address.toString(), password,
    ask: async (text, values = []) => (await pool.query({ text, values })).rows.map((r) => Row.parse(r)),
    drop: async () => { await pool.end(); await general.query({ text: `drop database if exists ${name} with (force)` }); await general.end() },
  }
}
