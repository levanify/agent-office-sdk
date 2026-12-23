import { actions, isRefusal } from '@office/core'
import { Contract, contactTables } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'

it('T13 publishes contact downloads only on installed hosts [cap:RT-01] [cap:WORK-K2]', () => {
  const formats = z.object({ properties: z.object({ format: z.object({ enum: z.array(z.string()) }) }) })
  const contract = new Contract()
  const original = [
    'office',
    'pdf',
    'png',
    'jpeg',
    'csv',
    'tsv',
    'ods',
    'xls',
    'xlsb',
    'doc',
    'odt',
    'rtf',
    'html',
    'original',
  ]
  for (const installed of [false, true]) {
    const kinds = new Set(installed ? ['records'] : [])
    const schema = formats.parse(contract.inputOf('download', kinds))
    expect(schema.properties.format.enum).toEqual(installed ? [...original, 'records'] : original)
  }
})

it('T13 accepts a portable contact base in the typed download contract [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', () => {
  expect(actions.download.input.safeParse({ id: 'a_contact', format: 'records' }).success).toBe(true)
})

it('A02 accepts only supported contact uploads and preserves the schema [cap:RT-01] [cap:CMD-RECORDS-CREATE-TABLE]', () => {
  const provider = contactTables()
  const field = { id: 'f_1', kind: 'email', label: 'Email', required: true }
  const archive = (fields: readonly unknown[]) =>
    new TextEncoder().encode(
      JSON.stringify({
        version: 1,
        title: 'Friends',
        tables: [{ definition: { id: 't_1', label: 'Work', fields }, rows: [] }],
      }),
    )
  const bytes = archive([field])
  const opened = provider.readOffice(bytes, 'Friends.records')
  expect(isRefusal(opened)).toBe(false)
  if (isRefusal(opened)) throw Error(opened.message)
  const unpack = (input: Uint8Array) => z.json().parse(JSON.parse(new TextDecoder().decode(input)))
  expect(unpack(opened.snapshot)).toEqual(unpack(bytes))
  for (const bad of [archive([field, field]), archive([{ ...field, kind: 'number' }]), bytes.slice(0, -1)])
    expect(provider.readOffice(bad, 'Friends.records')).toMatchObject({ refused: 'invalid' })
  expect(provider.readOffice(bytes, 'Friends.xlsx')).toMatchObject({ refused: 'invalid' })
  expect(provider.capabilities.office).toBe(false)
})
