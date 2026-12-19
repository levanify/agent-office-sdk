import { randomBytes } from 'node:crypto'
import { Pool } from 'pg'
import { z } from 'zod'
import { migrate } from './migrate.ts'

const Row = z.record(z.string(), z.unknown())
export interface ScratchDatabase {
  readonly owner: string
  readonly password: string
  readonly ask: (text: string, values?: readonly unknown[]) => Promise<readonly z.infer<typeof Row>[]>
  readonly drop: () => Promise<void>
}
export async function scratchDatabase(owner: string, password: string, report: (error: unknown) => void): Promise<ScratchDatabase> {
  const name = `test_${randomBytes(6).toString('hex')}`, general = new Pool({ connectionString: owner, max: 1 }), address = new URL(owner)
  general.on('error', report)
  address.pathname = `/${name}`
  await general.query({ text: `create database ${name}` })
  await migrate(address.toString(), password)
  const pool = new Pool({ connectionString: address.toString(), max: 2 })
  pool.on('error', report)
  pool.on('connect', (client) => { client.on('error', report) })
  return {
    owner: address.toString(), password,
    ask: async (text, values = []) => (await pool.query({ text, values })).rows.map((r) => Row.parse(r)),
    drop: async () => { await pool.end(); await general.query({ text: `drop database if exists ${name} with (force)` }); await general.end() },
  }
}
