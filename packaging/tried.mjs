export function tried() {
  const count = { good: 0, bad: 0 }
  const check = (what, isGood, seen) => {
    count[isGood ? 'good' : 'bad']++
    process.stdout.write(`${isGood ? 'good' : 'BAD '}  ${what}${isGood || seen === undefined ? '' : `: ${JSON.stringify(seen).slice(0, 300)}`}\n`)
  }
  return {
    check,
    refuses: async (what, ask) => { const reply = await ask(); check(what, ['not_found', 'not_allowed'].includes(reply.refused), reply) },
    done: () => {
      process.stdout.write(`\n${count.good} good, ${count.bad} bad\n`)
      process.exitCode = count.bad === 0 ? 0 : 1
    },
  }
}
