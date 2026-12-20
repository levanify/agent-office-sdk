import { isRefusal } from '@office/core'
import { expect, test } from 'vitest'

const fields = [
  { id: 'f_1', label: 'Work', kind: 'email', required: true },
  { id: 'f_2', label: 'Work', kind: 'phone', required: false },
  { id: 'f_3', label: 'Link', kind: 'url', required: false },
  { id: 'f_4', label: 'Memo', kind: 'text', required: false },
]
const email = { field: 'f_1', display: 'Team+uk@EXAMPLE.org' }

test('F09 preserves contact display and separates typed values from text [cap:RT-01]', async () => {
  const { contactSchema } = await import('../public.ts')
  const schema = contactSchema(fields)
  if (isRefusal(schema)) throw new Error(schema.message)
  const url = 'https://example.org/a?q=1'
  expect(schema.row([{ field: 'f_4', display: email.display }, { field: 'f_3', display: url }, email, { field: 'f_2', display: '+44 20 7946 0000' }])).toEqual([
    { ...email, kind: 'email', value: 'Team+uk@example.org' },
    { field: 'f_2', display: '+44 20 7946 0000', kind: 'phone', value: '+442079460000' },
    { field: 'f_3', display: url, kind: 'url', value: url },
    { field: 'f_4', display: email.display, kind: 'text', value: email.display },
  ])
  expect(schema.row([email, { field: 'f_4', display: '' }])).toMatchObject([
    email, { value: null }, { value: null }, { value: '' },
  ])
})

test('A09 refuses ambiguous schema and malformed contact assignments atomically [cap:RT-01]', async () => {
  const { contactSchema } = await import('../public.ts')
  const schema = contactSchema(fields)
  if (isRefusal(schema)) throw new Error(schema.message)
  expect(contactSchema([...fields, ...fields])).toMatchObject({ refused: 'invalid' })
  for (const inputs of [[], [email, email], [{ ...email, display: null }], [{ ...email, display: 'a..b@example.org' }],
    [email, { field: 'f_2', display: 'abcd1234567' }], [email, { field: 'f_9', display: null }],
    ...['javascript:alert(1)', email.display, 'https://user@example.org', 'https://a..com', 'https://example.org/a b'].map(display => [email, { field: 'f_3', display }])]) {
    expect(schema.row(inputs)).toMatchObject({ refused: 'invalid' })
  }
})

test('A09 refuses missing URL hosts and unbalanced phone groups [cap:RT-01]', async () => {
  const { contactSchema } = await import('../public.ts')
  const schema = contactSchema(fields)
  if (isRefusal(schema)) throw new Error(schema.message)
  expect(schema.row([email, { field: 'f_2', display: '+44 (20 7946 0000' }])).toMatchObject({ refused: 'invalid' })
  expect(schema.row([email, { field: 'f_3', display: 'https:///example.org' }])).toMatchObject({ refused: 'invalid' })
})
