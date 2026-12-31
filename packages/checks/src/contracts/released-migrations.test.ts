import { createHash } from 'node:crypto'
import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'
import { Schema } from 'effect'

const listed = new URL('./released-migrations.json', import.meta.url),
  folder = fileURLToPath(new URL('../../../server/migrations/', import.meta.url))

it('V05 never changes a step of the database that customers have, and only adds new ones behind it [cap:WORK-H1]', async () => {
  const released = Schema.decodeUnknownSync(Schema.Record(Schema.String, Schema.String))(
      JSON.parse(await readFile(listed, 'utf8')),
    ),
    names = (await readdir(folder)).sort(),
    known = Object.keys(released),
    now = await Promise.all(
      known.map(async (name) => [
        name,
        createHash('sha256')
          .update(await readFile(`${folder}${name}`))
          .digest('hex'),
      ]),
    )
  expect(names.slice(0, known.length)).toEqual(known)
  expect(Object.fromEntries(now)).toEqual(released)
})
