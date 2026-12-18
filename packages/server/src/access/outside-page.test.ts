import { describe, expect, it } from 'vitest'
import { isOutside, readOutside } from './outside-page.ts'

describe('pages of other people that the server reads', () => {
  it('T12 tells addresses inside a network from those that everybody can reach', () => {
    const inside = ['127.0.0.1', '10.1.2.3', '172.31.255.255', '192.168.0.1', '169.254.169.254', '100.64.0.1', '0.0.0.0', '224.0.0.1', '255.255.255.255', '::1', '::', '::ffff:10.0.0.1', '::ffff:8.8.8.8', 'fe80::1', 'fc00::1', 'fd12:3456::1', 'ff02::1', '2002:a00:1::', '2001:0:1::', '64:ff9b::a00:1', 'nonsense', '']
    const outside = ['8.8.8.8', '172.32.0.1', '100.128.0.1', '192.169.0.1', '2606:4700::1111', '2a00:1450:4001::1']
    expect(inside.filter(isOutside)).toEqual([])
    expect(outside.filter((a) => !isOutside(a))).toEqual([])
  })
  it.each(['https://localhost/app.json', 'https://127.0.0.1/app.json', 'https://[::1]/app.json', 'https://2130706433/app.json', 'https://0x7f.1/app.json', 'https://example.com:8443/app.json', 'http://example.com/app.json', 'https://me:secret@example.com/app.json'])('T12 does not read %s', async (address) => {
    expect(['invalid', 'not_allowed']).toContain(await readOutside(new URL(address), []).then((r) => (typeof r === 'string' ? 'read' : r.refused)))
  })
})
