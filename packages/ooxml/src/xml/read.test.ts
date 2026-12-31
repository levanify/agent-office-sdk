import { describe, expect, it } from 'vitest'
import { BrokenXml } from './damage.ts'
import { readXml } from './read.ts'

const wrong: readonly (readonly [string, string])[] = [
  ['an attribute that stands twice', '<c r="A1" r="B7"><v>5</v></c>'],
  ['an attribute name with a space in it', '<c r s="1"/>'],
  ['an attribute without a name', '<c ="1"/>'],
  ['a tag that closes itself and does not end', '<a><b/ c="1"></a>'],
  ['a tag that closes itself at the end of the file', '<a/'],
  ['a tag without a name', '<a>< b/></a>'],
  ['two values without a space between them', '<c r="A1"s="2"/>'],
  ['an attribute that would be lost', '<c __proto__="1"/>'],
  ['words after the root', '<a/>more'],
  ['words before the root', 'more<a/>'],
  ['a block of text after the root', '<a/><![CDATA[more]]>'],
  ['a reference without its end', '<a>1 &lt 2</a>'],
  ['a lone ampersand', '<a>Net & gross</a>'],
  ['a reference that nobody defined', '<a>&euro;</a>'],
  ['a lone ampersand in a value', '<a b="x & y"/>'],
  ['a number with letters behind it', '<a>&#65x;</a>'],
  ['a number of a wrong kind', '<a>&#x4G;</a>'],
  ['a letter that does not exist', '<a>&#x110000;</a>'],
  ['half a letter', '<a>&#xD83D;</a>'],
  ['a sign that no file may hold', '<a>&#0;</a>'],
]
describe('reading XML', () => {
  it.each(wrong)('F08 refuses %s instead of reading something else', (_what, text) => {
    expect(() => readXml(text)).toThrow(BrokenXml)
  })
  it('F08 reads what is written unusually and correctly', () => {
    expect(
      readXml(
        '\uFEFF<?xml version="1.0"?>\r\n<!-- x -->\n<a  b = \'1 "2"\'\n c="&#x41;&#66;&amp;&lt;&gt;&quot;&apos;"  ><d />&#128512;<![CDATA[x & <y>]]></a  >\n<!-- & -->\n',
      ),
    ).toEqual({
      name: 'a',
      attributes: { b: '1 "2"', c: 'AB&<>"\'' },
      children: [{ name: 'd', attributes: {}, children: [] }, '\u{1F600}', 'x & <y>'],
    })
  })
  it('F08 keeps an attribute that has the name of something every object has', () => {
    expect(readXml('<a constructor="1"/>').attributes).toEqual({ constructor: '1' })
  })
})
