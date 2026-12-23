import { Lifetime } from '@office/draw/editor'
import type { OpenStore, RecoveryPolicy } from '../connection/recovery-policy.ts'
import { report } from '../connection/failure.ts'

interface Envelope {
  readonly nonce: Uint8Array<ArrayBuffer>
  readonly data: ArrayBuffer
}
function readEnvelope(value: unknown): Envelope | undefined {
  if (value === undefined) return undefined
  if (
    typeof value !== 'object' ||
    value === null ||
    !('nonce' in value) ||
    !('data' in value) ||
    !(value.nonce instanceof Uint8Array) ||
    value.nonce.length !== 12 ||
    !(value.data instanceof ArrayBuffer)
  )
    throw new Error('Unreadable recovery record')
  return { nonce: new Uint8Array(value.nonce), data: value.data }
}
const storeName = 'pending'
function database(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('office-edit-journal', 1)
    const life = new Lifetime()
    let blocked = false
    life.listen<IDBOpenDBRequestEventMap, 'upgradeneeded'>(request, 'upgradeneeded', () => {
      request.result.createObjectStore(storeName)
    })
    life.listen<IDBOpenDBRequestEventMap, 'blocked'>(request, 'blocked', () => {
      blocked = true
      reject(new Error('Storage is in use'))
    })
    life.listen<IDBOpenDBRequestEventMap, 'error'>(request, 'error', () => {
      life.close()
      reject(request.error)
    })
    life.listen<IDBOpenDBRequestEventMap, 'success'>(request, 'success', () => {
      life.close()
      if (blocked) request.result.close()
      else resolve(request.result)
    })
  })
}
async function access(
  id: string,
  change?: (current: Envelope | undefined) => Envelope | undefined,
): Promise<Envelope | undefined> {
  const db = await database(),
    life = new Lifetime()
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, change === undefined ? 'readonly' : 'readwrite')
      const store = tx.objectStore(storeName),
        request = store.get(id)
      let next: Envelope | undefined
      life.listen<IDBRequestEventMap, 'success'>(request, 'success', () => {
        try {
          const current = readEnvelope(request.result)
          if (change === undefined) {
            next = current
            return
          }
          next = change(current)
          if (next === undefined) store.delete(id)
          else store.put(next, id)
        } catch (error) {
          tx.abort()
          report(error, reject)
        }
      })
      life.listen<IDBTransactionEventMap, 'abort'>(tx, 'abort', () => {
        reject(tx.error ?? new Error('Local recovery stopped'))
      })
      life.listen<IDBTransactionEventMap, 'complete'>(tx, 'complete', () => {
        resolve(next)
      })
    })
  } finally {
    life.close()
    db.close()
  }
}
export const encryptedEdits =
  (policy: RecoveryPolicy): OpenStore =>
  async (scope) => {
    const bytes = new TextEncoder(),
      additionalData = bytes.encode(JSON.stringify(scope))
    const key = await policy(scope)
    if (key === undefined) return undefined
    if (
      key.extractable ||
      key.type !== 'secret' ||
      key.algorithm.name !== 'AES-GCM' ||
      !key.usages.includes('encrypt') ||
      !key.usages.includes('decrypt')
    )
      throw new Error('Recovery needs a private encryption key')
    const id = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', additionalData)), (byte) =>
      byte.toString(16).padStart(2, '0'),
    ).join('')
    let current = await access(id)
    let text =
      current === undefined
        ? undefined
        : new TextDecoder('utf-8', { fatal: true }).decode(
            await crypto.subtle.decrypt({ name: 'AES-GCM', iv: current.nonce, additionalData }, key, current.data),
          )
    let serial = Promise.resolve(true)
    return {
      read: () => text,
      replace: (previous, next) => {
        serial = serial.then(async (ok) => {
          if (!ok || previous !== text) return false
          const nonce = crypto.getRandomValues(new Uint8Array(12))
          const saved =
            next === undefined
              ? undefined
              : {
                  nonce,
                  data: await crypto.subtle.encrypt(
                    { name: 'AES-GCM', iv: nonce, additionalData },
                    key,
                    bytes.encode(next),
                  ),
                }
          current = await access(id, (actual) => {
            if (
              actual === undefined
                ? current !== undefined
                : !actual.nonce.every((byte, i) => byte === current?.nonce[i])
            )
              throw new Error('Another page has updated the pending changes')
            return saved
          })
          text = next
          return true
        })
        return serial
      },
    }
  }
