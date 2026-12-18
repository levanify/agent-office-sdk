#!/usr/bin/env node
import { writeFile } from 'node:fs/promises'
import { createInterface } from 'node:readline/promises'
import { Writable } from 'node:stream'

const [address, file, called = 'Our application'] = process.argv.slice(2)
if (address === undefined || file === undefined || !URL.canParse(address)) {
  process.stderr.write('Makes a key with which your own server signs people in.\n  office-signing-key http://localhost:4100 ./office-key.json "Name of your application"\nIt asks for the email address and the password of an administrator\n')
  process.exit(2)
}
const server = new URL(address).origin, sight = { open: true }
const screen = new Writable({ write(part, _coding, then) { if (sight.open) process.stderr.write(part); then() } })
const lines = createInterface({ input: process.stdin, output: screen, terminal: process.stdin.isTTY === true }), answers = lines[Symbol.asyncIterator]()
async function ask(says, isSecret = false) {
  process.stderr.write(says)
  sight.open = !isSecret
  const { value, done } = await answers.next()
  sight.open = true
  if (isSecret) process.stderr.write('\n')
  if (done === true) throw new Error('There was no answer')
  return value.trim()
}
async function send(path, body, cookie) {
  const answer = await fetch(new URL(path, server), { method: 'POST', headers: { 'content-type': 'application/json', origin: server, ...(cookie === undefined ? {} : { cookie }) }, body: JSON.stringify(body) }), said = await answer.json()
  if (!answer.ok) throw new Error(said.error?.message ?? `The server said ${answer.status}`)
  return { said, cookie: answer.headers.getSetCookie().map((c) => c.split(';')[0]).join('; ') }
}
async function oneOf(organisations) {
  if (organisations.length < 2) return organisations[0]
  for (const [i, { name }] of organisations.entries()) process.stderr.write(`${i + 1}. ${name}\n`)
  return organisations[Number(await ask('Number of the organisation: ')) - 1]
}
try {
  const email = await ask('Email address: '), password = await ask('Password: ', true), { said: { arrival, organisations } } = await send('/sign-in', { email, password }), chosen = await oneOf(organisations)
  if (chosen === undefined) throw new Error('There is no such organisation')
  const { cookie } = await send('/sign-in/organisation', { arrival, organisation: chosen.id }), { said: key } = await send('/v1/signing-keys', { name: called }, cookie)
  await writeFile(file, `${JSON.stringify(key, undefined, 2)}\n`, { mode: 0o600, flag: 'wx' })
  await send('/sign-out', {}, cookie)
  process.stderr.write(`The key for ${chosen.name} is in ${file}. Whoever has it can sign in as anybody of ${chosen.name}, so keep it on your server only\n`)
} catch (error) {
  process.stderr.write(`${error.code === 'EEXIST' ? `${file} is there already. Give another name` : error.message}\n`)
  process.exitCode = 1
}
lines.close()
