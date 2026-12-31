import { Effect, Semaphore } from 'effect'
import { Lifetime } from '@office/draw/editor'
import type { OpenStore, PrivateStore, RecoveryPolicy } from '../connection/recovery-policy.ts'
import { Failure, failureFrom } from '../connection/failure.ts'
import { fromPromise, promised, type Work } from '../connection/page-runner.ts'

interface Envelope {
  readonly nonce: Uint8Array<ArrayBuffer>
  readonly data: ArrayBuffer
}
type Change = (current: Envelope | undefined) => { readonly next: Envelope | undefined } | Failure
const lost = (message: string): Failure => new Failure({ reason: 'not_kept', message })
function readEnvelope(value: unknown): Envelope | undefined | Failure {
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
    return lost('Unreadable recovery record')
  return { nonce: new Uint8Array(value.nonce), data: value.data }
}
const storeName = 'pending'
const database = (): Work<IDBDatabase> =>
  Effect.callback((resume) => {
    const request = indexedDB.open('office-edit-journal', 1)
    const life = new Lifetime()
    let isLeft = false
    life.listen<IDBOpenDBRequestEventMap, 'upgradeneeded'>(request, 'upgradeneeded', () => {
      request.result.createObjectStore(storeName)
    })
    life.listen<IDBOpenDBRequestEventMap, 'blocked'>(request, 'blocked', () => {
      isLeft = true
      resume(Effect.fail(lost('Storage is in use')))
    })
    life.listen<IDBOpenDBRequestEventMap, 'error'>(request, 'error', () => {
      life.close()
      resume(Effect.fail(failureFrom(request.error)))
    })
    life.listen<IDBOpenDBRequestEventMap, 'success'>(request, 'success', () => {
      life.close()
      if (isLeft) request.result.close()
      else resume(Effect.succeed(request.result))
    })
    return Effect.sync(() => {
      isLeft = true
    })
  })
const transaction = (db: IDBDatabase, id: string, change: Change | undefined): Work<Envelope | undefined> =>
  Effect.callback((resume) => {
    const life = new Lifetime(),
      tx = db.transaction(storeName, change === undefined ? 'readonly' : 'readwrite'),
      store = tx.objectStore(storeName),
      request = store.get(id)
    let next: Envelope | undefined
    const stop = (failure: Failure): void => {
      tx.abort()
      resume(Effect.fail(failure))
    }
    life.listen<IDBRequestEventMap, 'success'>(request, 'success', () => {
      const current = readEnvelope(request.result)
      if (current instanceof Failure) {
        stop(current)
        return
      }
      if (change === undefined) {
        next = current
        return
      }
      const changed = change(current)
      if (changed instanceof Failure) {
        stop(changed)
        return
      }
      next = changed.next
      if (next === undefined) store.delete(id)
      else store.put(next, id)
    })
    life.listen<IDBTransactionEventMap, 'abort'>(tx, 'abort', () => {
      life.close()
      resume(Effect.fail(tx.error === null ? lost('Local recovery stopped') : failureFrom(tx.error)))
    })
    life.listen<IDBTransactionEventMap, 'complete'>(tx, 'complete', () => {
      life.close()
      resume(Effect.succeed(next))
    })
  })
const access = (id: string, change?: Change): Work<Envelope | undefined> =>
  Effect.acquireUseRelease(
    database(),
    (db) => transaction(db, id, change),
    (db) =>
      Effect.sync(() => {
        db.close()
      }),
  )
const isPrivate = (key: CryptoKey): boolean =>
  !key.extractable &&
  key.type === 'secret' &&
  key.algorithm.name === 'AES-GCM' &&
  key.usages.includes('encrypt') &&
  key.usages.includes('decrypt')
const isSame = (one: Envelope | undefined, other: Envelope | undefined): boolean =>
  one === undefined ? other === undefined : one.nonce.every((byte, i) => byte === other?.nonce[i])

const privateStore = (key: CryptoKey, additionalData: Uint8Array<ArrayBuffer>): Work<PrivateStore> =>
  Effect.gen(function* () {
    const digest = yield* fromPromise(() => crypto.subtle.digest('SHA-256', additionalData)),
      id = Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join('')
    const first = yield* access(id)
    let current = first,
      isBroken = false,
      text =
        first === undefined
          ? undefined
          : new TextDecoder('utf-8', { fatal: true }).decode(
              yield* fromPromise(() =>
                crypto.subtle.decrypt({ name: 'AES-GCM', iv: first.nonce, additionalData }, key, first.data),
              ),
            )
    const sealed = (next: string): Work<Envelope> => {
      const nonce = crypto.getRandomValues(new Uint8Array(12)),
        algorithm = { name: 'AES-GCM', iv: nonce, additionalData }
      return Effect.map(
        fromPromise(() => crypto.subtle.encrypt(algorithm, key, new TextEncoder().encode(next))),
        (data) => ({ nonce, data }),
      )
    }
    const replace = (previous: string | undefined, next: string | undefined): Work<boolean> =>
      Effect.gen(function* () {
        if (isBroken || previous !== text) {
          isBroken = true
          return false
        }
        isBroken = true
        const saved = next === undefined ? undefined : yield* sealed(next)
        current = yield* access(id, (actual) =>
          isSame(actual, current) ? { next: saved } : lost('Another page has updated the pending changes'),
        )
        text = next
        isBroken = false
        return true
      })
    const oneByOne = Semaphore.makeUnsafe(1)
    return {
      read: () => text,
      replace: (previous, next) => promised(oneByOne.withPermit(replace(previous, next))),
    }
  })
export const encryptedEdits =
  (policy: RecoveryPolicy): OpenStore =>
  (scope) =>
    promised(
      Effect.flatMap(
        fromPromise(() => policy(scope)),
        (key) =>
          key === undefined
            ? Effect.succeed(undefined)
            : isPrivate(key)
              ? privateStore(key, new TextEncoder().encode(JSON.stringify(scope)))
              : Effect.fail(lost('Recovery needs a private encryption key')),
      ),
    )
