import { createPrivateKey, createPublicKey, generateKeyPairSync, randomUUID } from 'node:crypto'
import { access, mkdir, readFile, realpath, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { parseArgs } from 'node:util'

const { CompactSign } = await import(
  pathToFileURL(createRequire(new URL('../packages/server/package.json', import.meta.url)).resolve('jose')).href
)
const {
  positionals: [what, where],
  values,
} = parseArgs({
  allowPositionals: true,
  options: { key: { type: 'string' }, customer: { type: 'string' }, 'last-day': { type: 'string' } },
})
const usage = `Makes the pair of keys for licences, once, in a folder outside every repository:
  node packaging/licence.mjs pair ~/office-licence-keys
Signs a licence file for a customer:
  node packaging/licence.mjs sign acme.licence --key ~/office-licence-keys/private.pem --customer "Acme Ltd" --last-day 2027-12-31
`
async function repositoryAround(folder) {
  const here = await realpath(folder)
  for (let at = here; ; at = dirname(at)) {
    if (
      await access(join(at, '.git')).then(
        () => true,
        () => false,
      )
    )
      return at
    if (at === dirname(at)) return undefined
  }
}
async function pair(folder) {
  await mkdir(folder, { recursive: true, mode: 0o700 })
  const repository = await repositoryAround(folder)
  if (repository !== undefined)
    throw new Error(
      `${folder} is in the repository ${repository}. A private key never goes into a repository. Choose another folder`,
    )
  const { publicKey, privateKey } = generateKeyPairSync('ed25519')
  await writeFile(join(folder, 'private.pem'), privateKey.export({ type: 'pkcs8', format: 'pem' }), {
    mode: 0o600,
    flag: 'wx',
  })
  await writeFile(join(folder, 'public.pem'), publicKey.export({ type: 'spki', format: 'pem' }), { flag: 'wx' })
  return `${join(folder, 'private.pem')} signs licences. Keep a copy in a safe place, and show it to nobody\n${join(folder, 'public.pem')} goes into the image with: node packaging/image.mjs --licence-key ${join(folder, 'public.pem')}\n`
}
async function sign(file, { key, customer, 'last-day': lastDay }) {
  if (key === undefined || customer === undefined || customer.trim() === '' || lastDay === undefined)
    throw new Error(usage)
  if (!/^\d{4}-\d{2}-\d{2}$/.test(lastDay) || new Date(`${lastDay}T00:00:00Z`).toJSON()?.slice(0, 10) !== lastDay)
    throw new Error(`"${lastDay}" is not a day. Write it as 2027-12-31`)
  const now = new Date()
  if (lastDay < now.toISOString().slice(0, 10)) throw new Error(`${lastDay} is over already`)
  const secret = createPrivateKey(await readFile(key, 'utf8')),
    licence = { id: randomUUID(), customer: customer.trim(), issued: now.toISOString(), lastDay }
  if (secret.asymmetricKeyType !== 'ed25519') throw new Error('This key cannot sign licences. Make a pair with "pair"')
  const text = await new CompactSign(Buffer.from(JSON.stringify(licence)))
    .setProtectedHeader({ alg: 'EdDSA', typ: 'office-licence' })
    .sign(secret)
  await writeFile(file, `${text.match(/.{1,76}/g).join('\n')}\n`, { flag: 'wx' })
  return `${file} is the licence of ${licence.customer}. Its last day is ${lastDay}\nIt was signed with the key that belongs to:\n${createPublicKey(secret).export({ type: 'spki', format: 'pem' })}`
}
try {
  if (where === undefined || !['pair', 'sign'].includes(what)) throw new Error(usage)
  process.stdout.write(what === 'pair' ? await pair(resolve(where)) : await sign(where, values))
} catch (error) {
  process.stderr.write(
    `${error.code === 'EEXIST' ? `${error.path} is there already, and is not replaced` : error.message}\n`,
  )
  process.exitCode = 1
}
