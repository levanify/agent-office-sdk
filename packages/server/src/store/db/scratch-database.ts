import { randomBytes } from 'node:crypto'
import { Schema } from 'effect'
import { migrate } from './migrate.ts'
import { queries } from './postgres.ts'
import { postgres } from './open-pool.ts'

const Row = Schema.Record(Schema.String, Schema.Unknown)
export interface ScratchDatabase {
  readonly owner: string
  readonly password: string
  readonly ask: (text: string, values?: readonly unknown[]) => Promise<readonly (typeof Row.Type)[]>
  readonly drop: () => Promise<void>
}
export async function scratchDatabase(
  owner: string,
  password: string,
  report: (error: unknown) => void,
): Promise<ScratchDatabase> {
  const name = `test_${randomBytes(6).toString('hex')}`,
    address = new URL(owner)
  address.pathname = `/${name}`
  const general = postgres(owner, 'verification', 1, report)
  const remove = async (): Promise<void> => {
    try {
      await queries(general).query(`drop database if exists ${name} with (force)`)
    } finally {
      await general.close()
    }
  }
  try {
    await queries(general).query(`create database ${name}`)
  } catch (error) {
    await general.close()
    throw error
  }
  try {
    await migrate(address.toString(), password)
    const pool = postgres(address.toString(), 'verification', 2, report),
      client = queries(pool)
    return {
      owner: address.toString(),
      password,
      ask: async (text, values = []) =>
        (await client.query({ text, values })).rows.map((r) => Schema.decodeUnknownSync(Row)(r)),
      drop: async () => {
        try {
          await pool.close()
        } finally {
          await remove()
        }
      },
    }
  } catch (error) {
    await remove()
    throw error
  }
}
