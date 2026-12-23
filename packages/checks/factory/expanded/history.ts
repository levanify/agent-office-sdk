import { Buffer } from 'node:buffer'
import { z } from 'zod'
import { must } from '../closed/programs.ts'
import { fingerprint } from './catalog.ts'
import { MeasurementError } from './measured.ts'

const specs = 'docs/coverage/specifications.json'
const contract = z.looseObject({ purpose: z.string(), inputs: z.string() })
const identities = z.array(z.object({ id: z.string().min(1) }))
const revision = /^[a-f0-9]{40}$/
interface CaseRevision {
  readonly id: string
  readonly file: string
  readonly title: string
  readonly digest: string
  readonly paths: readonly string[]
  readonly report: string
  readonly introduction?: boolean
  readonly repeatOf?: string
  readonly correctedFixture?: boolean
}
interface Snapshot {
  readonly build: string
  readonly path: string
  readonly digest: string
  readonly measured: boolean
}
type Git = (args: readonly string[], lines?: readonly string[]) => Promise<string>
type ReadBlob = (text: string) => void
async function contents(git: Git, objects: ReadonlyMap<string, readonly ReadBlob[]>): Promise<void> {
  const names = [...objects.keys()]
  for (let i = 0; i < names.length; i += 2) {
    const batch = names.slice(i, i + 2)
    const bytes = Buffer.from(await git(['cat-file', '--batch'], batch))
    let offset = 0
    for (const name of batch) {
      const end = bytes.indexOf(10, offset)
      const [oid, type, size, extra] = bytes.toString('utf8', offset, end).split(' ')
      if (
        end < 0 ||
        oid !== name ||
        type !== 'blob' ||
        extra !== undefined ||
        !Number.isSafeInteger(Number(size)) ||
        Number(size) < 0
      )
        throw new Error('Unexpected Git object ' + name)
      offset = end + 1 + Number(size)
      if (bytes[offset] !== 10) throw new Error('Truncated Git object ' + name)
      const text = bytes.toString('utf8', end + 1, offset)
      for (const check of objects.get(name) ?? []) check(text)
      offset++
    }
    if (offset !== bytes.length) throw new Error('Extra Git object data')
  }
}

async function blobs(git: Git, paths: ReadonlySet<string>): Promise<ReadonlyMap<string, string>> {
  if (paths.size === 0) return new Map()
  const lines = (await git(['cat-file', '--batch-check'], [...paths])).trimEnd().split('\n')
  if (lines.length !== paths.size) throw new Error('Incomplete evidence history')
  const result = new Map<string, string>()
  let i = 0
  for (const path of paths) {
    const line = lines[i++]
    if (line === path + ' missing') continue
    const id = /^([0-9a-f]{40}) blob [0-9]+$/.exec(line ?? '')?.[1]
    if (id === undefined) throw new Error('Invalid Git blob for ' + path)
    result.set(path, id)
  }
  return result
}

const contractOf = (text: string): string =>
  JSON.stringify({
    ...contract.parse(JSON.parse(text)),
    purpose: '',
    inputs: contract.parse(JSON.parse(text)).inputs.replace(/ under schema [a-f0-9]{64}$/, ''),
  })
const commandPath = (id: string): string => 'docs/coverage/commands/' + id + '.json'
export class ProofHistory {
  readonly #pins: ReadonlyMap<string, string>
  readonly #earlier: ReadonlyMap<string, readonly string[]>
  constructor(pins: ReadonlyMap<string, string>, earlier: ReadonlyMap<string, readonly string[]> = new Map()) {
    this.#pins = pins
    this.#earlier = earlier
  }
  readonly #builds = new Set<string>()
  readonly #cases = new Map<string, CaseRevision[]>()
  readonly #snapshots = new Array<Snapshot>()
  build(id: string): void {
    this.#builds.add(id)
  }
  red(
    build: string,
    failure: CaseRevision & { readonly setup?: { readonly build: string; readonly digest: string } },
  ): void {
    const { setup, ...test } = failure
    if (setup === undefined) return this.#checkCase(build, test)
    this.build(setup.build)
    this.#checkCase(setup.build, { ...test, digest: setup.digest, introduction: true })
    this.#checkCase(build, { ...test, repeatOf: setup.build })
  }
  #checkCase(build: string, test: CaseRevision): void {
    const checks = this.#cases.get(build) ?? []
    checks.push(test)
    this.#cases.set(build, checks)
  }
  snapshot(item: Snapshot): void {
    this.#snapshots.push(item)
  }
  async verify(repository: string, implementation: (path: string) => boolean): Promise<void> {
    if (this.#builds.size === 0) return
    const git: Git = (args, lines) => {
      if (lines?.some((line) => /[\r\n\0]/.test(line)) === true)
        throw new Error('Unexpected newline in evidence request')
      return must('git', args, { in: repository, says: lines === undefined ? '' : lines.join('\n') + '\n' })
    }
    const parents = new Map<string, string | undefined>()
    for (const row of (await git(['rev-list', '--parents', 'HEAD'])).trim().split('\n')) {
      const [id, parent] = row.split(' ')
      if (id === undefined || !revision.test(id)) throw new Error('Invalid Git revision')
      parents.set(id, parent)
    }
    const head = parents.keys().next().value
    for (const build of this.#builds) if (!parents.has(build)) throw new Error(build + ' is not an ancestor of HEAD')
    if (head === undefined) throw new Error('Missing verification revision')
    const paths = new Set(this.#snapshots.map(({ build, path }) => build + ':' + path)),
      pairs: string[] = []
    for (const [build, failures] of this.#cases) {
      const parent = parents.get(build)
      if (parent === undefined) throw new Error(build + ' has no prior specification revision')
      pairs.push(build + ' ' + parent)
      paths.add(parent + ':' + specs)
      for (const { id, file, paths: sources } of failures) {
        if (this.#pins.has(id)) paths.add(parent + ':' + commandPath(id))
        paths.add(build + ':' + file)
        paths.add(parent + ':' + file)
        for (const source of sources) {
          paths.add(head + ':' + source)
          paths.add(build + ':' + source)
        }
      }
    }
    if (pairs.length > 0) {
      const diff = await git(
        ['diff-tree', '--stdin', '--always', '--format=%x00%H', '-r', '-z', '--name-only', '--no-renames'],
        pairs,
      )
      const entries = diff.slice(1, -1).split('\0\0')
      if (!diff.startsWith('\0') || !diff.endsWith('\0') || entries.length !== pairs.length)
        throw new Error('Incomplete red revision history')
      for (const [index, entry] of entries.entries()) {
        const [build, ...changes] = entry.split('\0')
        if (build !== pairs[index]?.slice(0, 40)) throw new Error('Unexpected red revision')
        for (const change of changes)
          if (implementation(change.replace(/^\n/, '')))
            throw new Error(build + ' red commit includes implementation in ' + change.trim())
      }
    }
    const ids = await blobs(git, paths),
      pending = new Map<string, ReadBlob[]>(),
      requested = new Map<string, Set<string>>(),
      reworded = new Map<string, readonly string[]>()
    const expectBlob = (name: string, check: ReadBlob): void => {
      const checks = pending.get(name) ?? []
      checks.push(check)
      pending.set(name, checks)
    }
    const requireId = (name: string): string => {
      const oid = ids.get(name)
      if (oid === undefined) throw new Error(name + ' missing from evidence build')
      return oid
    }
    for (const [build, failures] of this.#cases) {
      const before = parents.get(build) + ':',
        catalogue = requireId(before + specs)
      const required = requested.get(catalogue) ?? new Set<string>()
      requested.set(catalogue, required)
      for (const {
        id,
        digest,
        title,
        file,
        paths: sources,
        report,
        repeatOf,
        correctedFixture,
        introduction,
      } of failures) {
        const pin = this.#pins.get(id)
        if (pin === undefined) required.add(id)
        else {
          const prior = ids.get(before + commandPath(id))
          if (prior === undefined) throw new MissingSpecification(id)
          expectBlob(prior, (text) => {
            const given = fingerprint(text)
            if (given === pin) return
            if (this.#earlier.get(id)?.includes(given) !== true) throw new MissingSpecification(id)
            reworded.set(id, [...(reworded.get(id) ?? []), text])
          })
        }
        expectBlob(requireId(build + ':' + file), (text) => {
          if (fingerprint(text) !== digest) throw new Error(file + ' changed after the failure')
          if (introduction && !text.includes(title)) throw Error(report + ' missing setup case')
        })
        const old = ids.get(before + file)
        if (introduction && old !== undefined) throw Error(report + ' setup file already existed')
        if (repeatOf !== undefined) {
          const initial = this.#cases.get(repeatOf)?.filter((first) => first.id === id && first.file === file)
          const introduced = parents.get(repeatOf)
          const supported =
            correctedFixture === true
              ? introduced !== undefined &&
                !ids.has(introduced + ':' + file) &&
                initial !== undefined &&
                initial.length > 0 &&
                initial.every((first) => first.title !== title)
              : initial?.some((first) => first.title === title) === true
          if (parents.get(build) !== repeatOf || old === undefined || !supported)
            throw Error(report + ' requires its immediately preceding first failure')
          expectBlob(old, (text) => {
            if (!text.includes(title)) throw Error(report + ' original case missing')
          })
        } else if (old !== undefined)
          expectBlob(old, (text) => {
            if (text.includes(title)) throw new Error(report + ' test already present before red commit')
          })
        if (
          !sources.some(
            (path) => ids.has(head + ':' + path) && ids.get(build + ':' + path) !== ids.get(head + ':' + path),
          )
        )
          throw new Error(report + ' missing subsequent implementation')
      }
    }
    for (const [oid, required] of requested)
      expectBlob(oid, (text) => {
        const known = new Set(identities.parse(JSON.parse(text)).map(({ id }) => id))
        for (const id of required) if (!known.has(id)) throw new MissingSpecification(id)
      })
    for (const { build, path, digest, measured } of this.#snapshots)
      expectBlob(requireId(build + ':' + path), (text) => {
        if (fingerprint(text) === digest) return
        if (measured) throw new MeasurementError('revision', path + ' changed after measured run')
        throw new Error(path + ' changed after evidence build')
      })
    await contents(git, pending)
    for (const [id, texts] of reworded) {
      const now = await git(['show', head + ':' + commandPath(id)])
      if (fingerprint(now) !== this.#pins.get(id) || texts.some((text) => contractOf(text) !== contractOf(now)))
        throw new MissingSpecification(id)
    }
  }
}
class MissingSpecification extends Error {
  readonly reason = 'specification'
  constructor(id: string) {
    super(id + ' specification missing before red commit')
  }
}
