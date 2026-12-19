import { expect, it } from 'vitest'
import { called, thoseToShareWith } from './whom.ts'

const person = (id: string, name: string, email: string) => ({ id, name, email, colour: '#000000' })
const all = thoseToShareWith({ people: [person('u_1', 'Ada', 'ada@here.test'), person('u_2', 'Ada', 'ada@there.test'), person('u_3', 'Ben', 'ben@here.test'), person('u_4', 'Cas', 'cas@here.test'), person('u_5', 'Cas', 'cas@here.test')], teams: [{ id: 't_1', name: 'Ben' }, { id: 't_2', name: 'Deals' }] })
const says = (id: string): string => all.find((one) => one.id === id)?.says ?? ''

it('P05 shares with the one of two people of the same name that was chosen, and never with a name that fits several', () => {
  for (const id of all.map((one) => one.id)) expect(called(says(id), all)).toEqual({ is: 'one', to: id })
  expect(new Set(all.map((one) => one.says)).size).toBe(all.length)
  for (const name of ['Ada', ' ada ', 'Ben', 'Cas', 'cas@here.test']) expect(called(name, all)).toEqual({ is: 'several' })
})
it('P05 takes an email address or a name that only one has, and leaves what nobody has to the server', () => {
  expect(called('ADA@there.test', all)).toEqual({ is: 'one', to: 'u_2' })
  expect(called('deals', all)).toEqual({ is: 'one', to: 't_2' })
  expect(called('new@else.test', all)).toEqual({ is: 'one', to: 'new@else.test' })
})
it('P05 shows a name alone when the server keeps the address to itself, and leaves a typed address to the server', () => {
  const unseen = thoseToShareWith({ people: [{ id: 'u_1', name: 'Ada', colour: '#000000' }], teams: [] })
  expect(unseen[0]?.says).toBe('Ada')
  expect(called('Ada', unseen)).toEqual({ is: 'one', to: 'u_1' })
  expect(called('ada@here.test', unseen)).toEqual({ is: 'one', to: 'ada@here.test' })
})
