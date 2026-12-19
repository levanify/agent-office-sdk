import { lookup } from 'node:dns/promises'
import { request } from 'node:https'
import { BlockList, isIP, isIPv4 } from 'node:net'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { limits } from './limits.data.ts'
import { insideV4, insideV6, outsideV6 } from './addresses-inside.data.ts'

const most = limits.bytes.description, patience = 5_000
const listOf = (type: 'ipv4' | 'ipv6', ranges: readonly (readonly [string, number])[]): BlockList => { const list = new BlockList(); for (const [net, bits] of ranges) list.addSubnet(net, bits, type); return list }
export function isOutside(address: string): boolean {
  if (isIPv4(address)) return !listOf('ipv4', insideV4).check(address, 'ipv4')
  return isIP(address) === 6 && listOf('ipv6', [outsideV6]).check(address, 'ipv6') && !listOf('ipv6', insideV6).check(address, 'ipv6')
}
const unreachable = (host: string): Refusal => refuse('unreachable', `${host} did not answer as expected`)

export async function readOutside(url: URL, internalHosts: readonly string[]): Promise<string | Refusal> {
  const { protocol, host, hostname, port, pathname, search, username, password, hash } = url, isInternal = internalHosts.includes(host)
  if (protocol !== 'https:' || username !== '' || password !== '' || hash !== '' || isIP(hostname.replace(/^\[|\]$/g, '')) !== 0 || (port !== '' && !isInternal)) return refuse('invalid', 'This has to be an address that begins with https and a name, without a port')
  const found = await lookup(hostname, { all: true }).catch(() => refuse('unreachable', `There is no website with the name ${hostname}`))
  if (isRefusal(found)) return found
  const [first] = found
  if (first === undefined) return unreachable(host)
  if (!isInternal && !found.every(({ address }) => isOutside(address))) return refuse('not_allowed', `${host} is inside a private network, and we only read addresses that everybody can reach`)
  return new Promise((done) => {
    const no = (error?: Error): void => { done(error?.name === 'TimeoutError' ? refuse('took_too_long', `${host} did not answer within ${patience / 1_000} seconds. Try again`) : unreachable(host)) }
    const asked = request({ host: first.address, servername: hostname, port: port === '' ? 443 : Number(port), path: `${pathname}${search}`, agent: false, signal: AbortSignal.timeout(patience), headers: { host, accept: 'application/json' } }, (answer) => {
      const parts: Uint8Array[] = [], isJson = /^application\/(?:[\w.-]+\+)?json\b/.test(answer.headers['content-type'] ?? '')
      let size = 0
      answer.on('error', no)
      if (answer.statusCode !== 200 || !isJson) { no(); asked.destroy(); return }
      answer.on('data', (part: Uint8Array) => { size += part.length; if (size > most) { no(); asked.destroy() } else parts.push(part) })
      answer.on('end', () => { done(new TextDecoder().decode(Buffer.concat(parts))) })
    })
    asked.on('error', no)
    asked.end()
  })
}
