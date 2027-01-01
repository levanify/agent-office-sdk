import { describe, expect, it } from 'vitest'
import { BrokenXml } from './damage.ts'
import { readXml } from './read.ts'
import { checkWhole } from './whole.ts'

const whole =
  '<?xml version="1.0"?><a x="1" y=\'2\'>t &amp; u<b:c/><d z = "&#65;">v<![CDATA[<q>]]></d ><!-- n --><e f="1"></e></a>'
const bits = ['', '<', '>', '/', '"', "'", '=', ' ', '&', 'a', '<d>', '</d>', '<!--', '-->', ']]>', 'x="1"', ';', '?>']
const refuses = (work: () => unknown): boolean => {
  try {
    work()
    return false
  } catch (problem) {
    if (problem instanceof BrokenXml) return true
    throw problem
  }
}
describe('the check that a part is whole before it is read in pieces', () => {
  it('V11 refuses everything that the full reader refuses', () => {
    const taken: string[] = []
    for (let at = 0; at < whole.length; at++)
      for (const gone of [0, 1, 3])
        for (const bit of bits) {
          const text = whole.slice(0, at) + bit + whole.slice(at + gone)
          if (
            refuses(() => readXml(text)) &&
            !refuses(() => {
              checkWhole(text)
            })
          )
            taken.push(text)
        }
    expect(taken).toEqual([])
    expect(
      refuses(() => {
        checkWhole(whole)
      }),
    ).toBe(false)
  })
  it.each([2, 11, 12, 13, 40])('V11 finds an attribute that stands twice among %d', (count) => {
    const tag = (last: string): string =>
      `<a ${Array.from({ length: count }, (_, i) => `x${i}="1"`).join(' ')} ${last}="2"/>`
    expect([
      refuses(() => {
        checkWhole(tag('y'))
      }),
      refuses(() => {
        checkWhole(tag('x0'))
      }),
      refuses(() => {
        checkWhole(tag(`x${count - 1}`))
      }),
    ]).toEqual([false, true, true])
  })
})
