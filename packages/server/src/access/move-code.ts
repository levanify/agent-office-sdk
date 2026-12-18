import { createPublicKey, generateKeyPairSync, type KeyObject } from 'node:crypto'
import { refuse, type Refusal } from '@office/core'

const begins = 'office-move-', smallest = 3_072
export function newMoveKey(): { readonly code: string; readonly privateKey: string } {
  const { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: smallest })
  return { code: `${begins}${publicKey.export({ type: 'spki', format: 'der' }).toString('base64url')}`, privateKey: privateKey.export({ type: 'pkcs8', format: 'pem' }).toString() }
}
export function keyInCode(code: string): KeyObject | Refusal {
  const says = `This is not the code of a server. The person who looks after the new server makes it there. It begins with "${begins}"`, text = code.replace(/\s/g, '')
  if (!text.startsWith(begins)) return refuse('invalid', says)
  try {
    const key = createPublicKey({ key: Buffer.from(text.slice(begins.length), 'base64url'), type: 'spki', format: 'der' })
    return key.asymmetricKeyType === 'rsa' && (key.asymmetricKeyDetails?.modulusLength ?? 0) >= smallest ? key : refuse('invalid', says)
  } catch { return refuse('invalid', says) }
}
